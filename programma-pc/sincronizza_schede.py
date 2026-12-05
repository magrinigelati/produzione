"""
Magrini - Sincronizzazione schede di produzione
Legge (solo in lettura) la cartella delle schede sul server, converte ogni
xls/xlsx in PDF e anteprime, e le carica su Cloudflare tramite la funzione
della produzione. Gira da solo in background sul PC dell'ufficio.

Uso:
  pythonw sincronizza_schede.py            -> ciclo continuo (ogni N minuti)
  python  sincronizza_schede.py --una-volta -> un solo giro, utile per prova
"""
import configparser, hashlib, io, json, logging, os, re, shutil, subprocess, sys, tempfile, time
from datetime import datetime
from pathlib import Path

import pymupdf as fitz
import requests
from PIL import Image

BASE = Path(__file__).resolve().parent
CFG = configparser.ConfigParser()
CFG.read(BASE / "config.ini", encoding="utf-8")
C = CFG["schede"]
CARTELLA = Path(C.get("cartella"))
URL = C.get("indirizzo_funzione", "").rstrip("/")
CHIAVE = C.get("chiave_sync", "")
SOFFICE = C.get("libreoffice", r"C:\Program Files\LibreOffice\program\soffice.exe")
MINUTI = C.getint("ogni_minuti", 5)
DPI = C.getint("dpi_anteprime", 110)
PROVA_LOCALE = C.get("prova_cartella_locale", "").strip()  # solo per collaudo
STATO = BASE / "stato.json"
ESTENSIONI = {".xls", ".xlsx", ".xlsm"}
ESCLUDI = ("copia di", "zzz")  # copie e modelli: non vanno nell'app
VERSIONE_LETTURA = 2  # se cambia, tutte le schede vengono rilette e ricaricate

logging.basicConfig(filename=BASE / "sincronizza.log", level=logging.INFO,
                    format="%(asctime)s %(levelname)s %(message)s", encoding="utf-8")
log = logging.getLogger()
log.addHandler(logging.StreamHandler(sys.stdout))


# ---------- destinazione ----------
class Destinazione:
    def metti(self, chiave, dati, tipo): ...
    def togli(self, chiave): ...

class Cloudflare(Destinazione):
    def __init__(self):
        self.s = requests.Session()
        self.s.headers["x-sync-key"] = CHIAVE
    def metti(self, chiave, dati, tipo):
        r = self.s.put(f"{URL}/api/sync/{chiave}", data=dati, headers={"content-type": tipo}, timeout=120)
        r.raise_for_status()
    def togli(self, chiave):
        r = self.s.delete(f"{URL}/api/sync/{chiave}", timeout=60)
        if r.status_code not in (200, 404):
            r.raise_for_status()

class Locale(Destinazione):  # collaudo senza internet
    def __init__(self, d): self.d = Path(d)
    def metti(self, chiave, dati, tipo):
        p = self.d / chiave; p.parent.mkdir(parents=True, exist_ok=True); p.write_bytes(dati)
    def togli(self, chiave):
        p = self.d / chiave
        if p.exists(): p.unlink()


# ---------- lettura scheda ----------
def converti_pdf(sorgente: Path, tmp: Path) -> Path:
    copia = tmp / ("scheda" + sorgente.suffix.lower())
    shutil.copy2(sorgente, copia)  # lavora su una copia: l'originale non si tocca
    profilo = (tmp / "lo_profilo").as_uri()
    subprocess.run([SOFFICE, f"-env:UserInstallation={profilo}", "--headless", "--norestore",
                    "--convert-to", "pdf", "--outdir", str(tmp), str(copia)],
                   check=True, timeout=180, capture_output=True)
    pdf = tmp / "scheda.pdf"
    if not pdf.exists():
        raise RuntimeError("conversione PDF non riuscita")
    return pdf

def titolo_bello(s):
    piccole = {"di", "da", "del", "della", "e", "con", "al", "alla", "in"}
    parole = s.strip().title().split()
    t = " ".join(w.lower() if i and w.lower() in piccole else w for i, w in enumerate(parole))
    return re.sub(r"([aeiouAEIOU])'(?=\s|$)", lambda m: {"a": "à", "e": "è", "i": "ì", "o": "ò", "u": "ù"}[m.group(1).lower()], t)

def riga_titolo(pagina):
    for b in pagina.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            t = "".join(sp["text"] for sp in l["spans"]).strip()
            if re.match(r"COD\.\s*\d{3,6}\s+\S", t, re.I):
                return re.sub(r"\s+", " ", t)
    return ""

def separa_formato(resto):
    """Nome = tutta la riga del titolo senza i formati; formati (pezzi, litri, grammi) a parte."""
    regole = [
        (r"\bPZ\.?\s*(\d+)", lambda m: f"Pz. {m.group(1)}"),
        (r"\bLT\.?\s*(\d+(?:[.,]\d+)?)", lambda m: f"Lt. {m.group(1)}"),
        (r"\b[Gg]\s?(\d{2,5})\b", lambda m: f"{m.group(1)} g"),
        (r"\b(\d+(?:[.,]\d+)?)\s*(gr|g|kg|ml|cl)\b", lambda m: f"{m.group(1)} {m.group(2).lower().replace('gr', 'g')}"),
    ]
    parti, testo = [], resto
    for rx, fmt in regole:
        for m in list(re.finditer(rx, testo, re.I)):
            parti.append(fmt(m))
        testo = re.sub(rx, " ", testo, flags=re.I)
    testo = re.sub(r"\s+", " ", testo).strip(" -–·.,")
    return testo, " · ".join(dict.fromkeys(parti))

def leggi_dati(doc, nome_file):
    tutto = " ".join(p.get_text() for p in doc)
    cod, nome, fmt = "", "", ""
    m = re.match(r"COD\.\s*(\d{3,6})\s+(.+)", riga_titolo(doc[0]) if len(doc) else "", re.I)
    if m:
        cod, resto = m.group(1), m.group(2).strip()
        nome, fmt = separa_formato(resto)
    nome = titolo_bello(nome) if nome else titolo_bello(Path(nome_file).stem.replace("_", " "))
    rev = re.search(r"Revisione\s*\d+\s*del\s*(\d{1,2}/\d{1,2}/\d{2,4})", tutto, re.I)
    pagine = []
    for i, p in enumerate(doc):
        t = p.get_text().upper()
        mr = re.search(r"MR\s*\d+\.\d+", t)
        if "CONTROLLO PESO" in t: tit = "Controllo peso"
        elif "TRACCIABILIT" in t: tit = "Tracciabilità"
        else: tit = f"Pagina {i + 1}"
        pagine.append({"t": tit, "mr": re.sub(r"\s+", " ", mr.group(0)) if mr else ""})
    cerca = re.sub(r"\s+", " ", tutto).lower()[:4000]
    return {"cod": cod, "nome": nome, "fmt": fmt, "rev": rev.group(1) if rev else "", "pagine": pagine, "testo": cerca}

def anteprime(doc):
    out = []
    for p in doc:
        pix = p.get_pixmap(dpi=DPI)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        b = io.BytesIO(); img.save(b, "WEBP", quality=72, method=6); out.append(b.getvalue())
    return out


# ---------- ciclo ----------
def carica_stato():
    try: return json.loads(STATO.read_text(encoding="utf-8"))
    except Exception: return {"file": {}}

def salva_stato(s):
    tmp = STATO.with_suffix(".tmp"); tmp.write_text(json.dumps(s, ensure_ascii=False, indent=1), encoding="utf-8"); tmp.replace(STATO)

def scansiona(noti):
    trovati = {}
    for root, _dirs, files in os.walk(CARTELLA):
        for f in files:
            p = Path(root) / f
            if f.startswith("~$") or p.suffix.lower() not in ESTENSIONI or f.lower().startswith(ESCLUDI):
                continue
            rel = str(p.relative_to(CARTELLA))
            if (p.parent / ("~$" + f)).exists():
                # aperta in Excel in questo momento: resta com'era, si aggiorna al giro dopo la chiusura
                if rel in noti:
                    trovati[rel] = {"mtime": noti[rel]["mtime"], "size": noti[rel]["size"]}
                continue
            st = p.stat()
            trovati[rel] = {"mtime": int(st.st_mtime), "size": st.st_size}
    return trovati

def giro(dest):
    if not CARTELLA.exists():
        log.warning("Cartella non raggiungibile: %s (salto il giro)", CARTELLA); return
    stato = carica_stato()
    noti = stato["file"]
    if stato.get("versione") != VERSIONE_LETTURA:
        for v in noti.values(): v["mtime"] = -1  # forza la rilettura di tutte le schede
        stato["versione"] = VERSIONE_LETTURA
    trovati = scansiona(noti)
    if not trovati and noti:
        log.warning("Nessuna scheda trovata: probabile problema di rete, non cancello niente"); return
    cambiati = 0
    for rel, info in sorted(trovati.items()):
        vecchio = noti.get(rel)
        if vecchio and vecchio["mtime"] == info["mtime"] and vecchio["size"] == info["size"]:
            continue
        ident = hashlib.sha1(rel.lower().encode("utf-8")).hexdigest()[:12]
        try:
            with tempfile.TemporaryDirectory() as t:
                pdf = converti_pdf(CARTELLA / rel, Path(t))
                doc = fitz.open(pdf)
                dati = leggi_dati(doc, rel)
                imgs = anteprime(doc)
                versione = str(info["mtime"])
                dest.metti(f"schede/{ident}/scheda.pdf", pdf.read_bytes(), "application/pdf")
                for i, b in enumerate(imgs):
                    dest.metti(f"schede/{ident}/p{i + 1}.webp", b, "image/webp")
                for i in range(len(imgs), (vecchio or {}).get("npag", 0)):
                    dest.togli(f"schede/{ident}/p{i + 1}.webp")
                doc.close()
            parti = Path(rel).parts
            noti[rel] = {**info, "id": ident, "npag": len(imgs), "v": versione,
                         "cartella": titolo_bello(parti[0]) if len(parti) > 1 else "Generali",
                         "file": Path(rel).name, "aggiornata": datetime.fromtimestamp(info["mtime"]).strftime("%d/%m/%Y"),
                         **dati}
            cambiati += 1
            log.info("Caricata: %s (%s %s)", rel, dati["cod"], dati["nome"])
        except Exception as e:
            log.error("Errore su %s: %s", rel, e)
    tolti = 0
    for rel in [r for r in noti if r not in trovati]:
        v = noti.pop(rel)
        try:
            dest.togli(f"schede/{v['id']}/scheda.pdf")
            for i in range(v.get("npag", 0)): dest.togli(f"schede/{v['id']}/p{i + 1}.webp")
            tolti += 1; log.info("Tolta (non più nella cartella): %s", rel)
        except Exception as e:
            noti[rel] = v; log.error("Errore nel togliere %s: %s", rel, e)
    if cambiati or tolti or not stato.get("indice_ok"):
        indice = {"aggiornato": datetime.now().strftime("%d/%m/%Y %H:%M"), "schede": [
            {k: v[k] for k in ("id", "cod", "nome", "fmt", "rev", "cartella", "file", "aggiornata", "pagine", "testo", "v")}
            for v in sorted(noti.values(), key=lambda x: (x["cod"] or "z", x["nome"]))]}
        dest.metti("index.json", json.dumps(indice, ensure_ascii=False).encode("utf-8"), "application/json")
        stato["indice_ok"] = True
        log.info("Indice aggiornato: %d schede (%d nuove o modificate, %d tolte)", len(noti), cambiati, tolti)
    salva_stato(stato)

def main():
    dest = Locale(PROVA_LOCALE) if PROVA_LOCALE else Cloudflare()
    una = "--una-volta" in sys.argv
    log.info("Avvio sincronizzazione schede da %s", CARTELLA)
    while True:
        try: giro(dest)
        except Exception as e: log.exception("Giro non riuscito: %s", e)
        if una: break
        time.sleep(MINUTI * 60)

if __name__ == "__main__":
    main()
