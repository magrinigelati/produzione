"""
Magrini - Sincronizzazione schede di produzione
Legge (solo in lettura) la cartella delle schede sul server, converte ogni
xls/xlsx in PDF e anteprime, e le carica su Cloudflare tramite la funzione
della produzione. Gira da solo in background sul PC dell'ufficio.

Uso:
  pythonw sincronizza_schede.py            -> ciclo continuo (ogni N minuti)
  python  sincronizza_schede.py --una-volta -> un solo giro, utile per prova
"""
import configparser, hashlib, io, json, logging, os, re, shutil, subprocess, sys, tempfile, time, zipfile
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
STAMPANTE = C.get("stampante", "").strip()  # vuoto = stampa diretta spenta
SECONDI_CODA = C.getint("controllo_stampa_secondi", 4)
FRONTE_RETRO = {"lungo": ",duplexlong", "corto": ",duplexshort", "no": ",simplex"}.get(C.get("fronte_retro", "lungo").strip().lower(), ",duplexlong")
PAGINE_ATTESE = C.getint("pagine_attese", 2)
def trova_sumatra():
    scelto = C.get("sumatrapdf", "").strip()
    candidati = [scelto, str(BASE / "SumatraPDF.exe"),
                 os.path.expandvars(r"%LOCALAPPDATA%\SumatraPDF\SumatraPDF.exe"),
                 r"C:\Program Files\SumatraPDF\SumatraPDF.exe", r"C:\Program Files (x86)\SumatraPDF\SumatraPDF.exe"]
    return next((c for c in candidati if c and Path(c).exists()), "")
STATO = BASE / "stato.json"
ESTENSIONI = {".xls", ".xlsx", ".xlsm"}
ESCLUDI = ("copia di", "zzz", ".")  # copie, modelli e file generici (nome che inizia con il punto): non vanno nell'app
VERSIONE_LETTURA = 2  # se cambia, tutte le schede vengono rilette e ricaricate
VERSIONE_ADATTA = 5
VERSIONE_CODICE = 3  # se cambia, vengono rilette solo le schede senza codice  # se cambia, vengono riconvertite solo le schede venute con troppe pagine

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
    def leggi(self, chiave):
        r = self.s.get(f"{URL}/api/sync/{chiave}", timeout=120)
        if r.status_code == 404: return None
        r.raise_for_status(); return r.content
    def elenco(self, prefisso):
        r = self.s.get(f"{URL}/api/sync/", params={"prefisso": prefisso}, timeout=60)
        r.raise_for_status(); return r.json().get("chiavi", [])

class Locale(Destinazione):  # collaudo senza internet
    def __init__(self, d): self.d = Path(d)
    def metti(self, chiave, dati, tipo):
        p = self.d / chiave; p.parent.mkdir(parents=True, exist_ok=True); p.write_bytes(dati)
    def togli(self, chiave):
        p = self.d / chiave
        if p.exists(): p.unlink()
    def leggi(self, chiave):
        p = self.d / chiave
        return p.read_bytes() if p.exists() else None
    def elenco(self, prefisso):
        return [str(x.relative_to(self.d)).replace(os.sep, "/") for x in self.d.glob(prefisso + "*") if x.is_file()]


# ---------- lettura scheda ----------
def _soffice_pdf(copia: Path, tmp: Path) -> Path:
    profilo = (tmp / "lo_profilo").as_uri()
    subprocess.run([SOFFICE, f"-env:UserInstallation={profilo}", "--headless", "--norestore",
                    "--convert-to", "pdf", "--outdir", str(tmp), str(copia)],
                   check=True, timeout=180, capture_output=True)
    pdf = tmp / (copia.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError("conversione PDF non riuscita")
    return pdf

def _fogli_visibili(z: zipfile.ZipFile) -> int:
    wb = z.read("xl/workbook.xml").decode("utf-8", "replace")
    return sum(1 for t in re.findall(r"<sheet\b[^>]*>", wb) if not re.search(r'state="(hidden|veryHidden)"', t))

def _riga_controllo_peso(z: zipfile.ZipFile, x: str):
    """Riga del foglio dove inizia il riquadro CONTROLLO PESO (None se non c'e)."""
    # titolo "CONTROLLO PESO" o "SCHEDA CONTROLLO PESO"; in mancanza, il codice modulo "MR 08.16"
    titolo = r"\s*(SCHEDA\s+(DI\s+)?)?CONTROLLO\s+(DEL\s+)?PESO\b"
    riserva = r"\s*MR\s*08\.16\b"
    righe, righe2 = [], []
    for r, t in re.findall(r'<c r="[A-Z]+(\d+)"[^>]*t="inlineStr"[^>]*>\s*<is>\s*<t[^>]*>([^<]*)', x):
        if re.match(titolo, t, re.I): righe.append(int(r))
        elif re.match(riserva, t, re.I): righe2.append(int(r))
    try:
        ss = z.read("xl/sharedStrings.xml").decode("utf-8", "replace")
        testi = ["".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S)) for si in re.findall(r"<si>(.*?)</si>", ss, re.S)]
        idx = {i for i, t in enumerate(testi) if re.match(titolo, t, re.I)}
        idx2 = {i for i, t in enumerate(testi) if re.match(riserva, t, re.I)}
        for r, t, v in re.findall(r'<c r="[A-Z]+(\d+)"([^>]*)>\s*<v>(\d+)</v>', x):
            if 't="s"' in t and int(v) in idx:
                righe.append(int(r))
            elif 't="s"' in t and int(v) in idx2:
                righe2.append(int(r))
    except KeyError:
        pass
    righe = righe or righe2
    return min(righe) if righe else None

def _adatta_foglio(x: str, altezza: int = 1, interruzione=None) -> str:
    """Imposta 'adatta a pagina' su un foglio, come in Excel > Layout di pagina: 1 pagina di larghezza e
    `altezza` pagine di altezza; con `interruzione` mette un salto pagina prima di quella riga."""
    x = re.sub(r"<rowBreaks\b.*?</rowBreaks>|<rowBreaks\b[^>]*/>|<colBreaks\b.*?</colBreaks>|<colBreaks\b[^>]*/>", "", x, flags=re.S)
    if re.search(r"<pageSetUpPr\b", x):
        x = re.sub(r"<pageSetUpPr\b([^>]*?)\s*/>", lambda m: "<pageSetUpPr" + re.sub(r'\s*fitToPage="[^"]*"', "", m.group(1)) + ' fitToPage="1"/>', x)
    elif re.search(r"<sheetPr\b[^>]*/>", x):
        x = re.sub(r"<sheetPr\b([^>]*?)\s*/>", r'<sheetPr\1><pageSetUpPr fitToPage="1"/></sheetPr>', x, count=1)
    elif "</sheetPr>" in x:
        x = x.replace("</sheetPr>", '<pageSetUpPr fitToPage="1"/></sheetPr>', 1)
    else:
        x = re.sub(r"(<worksheet\b[^>]*>)", r'\1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>', x, count=1)
    if re.search(r"<pageSetup\b", x):
        x = re.sub(r"<pageSetup\b([^>]*?)\s*(/?)>", lambda m: "<pageSetup" + re.sub(r'\s*(fitToWidth|fitToHeight)="[^"]*"', "", m.group(1)) + f' fitToWidth="1" fitToHeight="{altezza}"' + m.group(2) + ">", x, count=1)
    elif re.search(r"<pageMargins\b[^>]*/>", x):
        x = re.sub(r"(<pageMargins\b[^>]*/>)", rf'\1<pageSetup fitToWidth="1" fitToHeight="{altezza}"/>', x, count=1)
    else:
        return x
    if interruzione:
        salto = f'<rowBreaks count="1" manualBreakCount="1"><brk id="{interruzione - 1}" max="16383" man="1"/></rowBreaks>'
        x = re.sub(r"(<pageSetup\b[^>]*?/>|<pageSetup\b.*?</pageSetup>)", lambda m: m.group(1) + salto, x, count=1, flags=re.S)
    return x

def _scala_foglio(x: str, scala: int, interruzione: int) -> str:
    """Scala fissa (in %) senza 'adatta a pagina', con salto pagina prima di `interruzione`."""
    x = re.sub(r"<rowBreaks\b.*?</rowBreaks>|<rowBreaks\b[^>]*/>|<colBreaks\b.*?</colBreaks>|<colBreaks\b[^>]*/>", "", x, flags=re.S)
    x = re.sub(r"<pageSetUpPr\b[^>]*/>", "", x)
    salto = f'<rowBreaks count="1" manualBreakCount="1"><brk id="{interruzione - 1}" max="16383" man="1"/></rowBreaks>'
    pulisci = lambda a: re.sub(r'\s*(scale|fitToWidth|fitToHeight)="[^"]*"', "", a)
    if re.search(r"<pageSetup\b[^>]*?/>", x):
        return re.sub(r"<pageSetup\b([^>]*?)\s*/>", lambda m: f'<pageSetup{pulisci(m.group(1))} scale="{scala}"/>' + salto, x, count=1)
    if re.search(r"<pageMargins\b[^>]*/>", x):
        return re.sub(r"(<pageMargins\b[^>]*/>)", lambda m: m.group(1) + f'<pageSetup scale="{scala}"/>' + salto, x, count=1)
    return x

def _riscrivi(copia: Path, dest: Path, fogli_xml, trasforma):
    with zipfile.ZipFile(copia) as zi, zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            dati = zi.read(it.filename)
            if it.filename in fogli_xml:
                dati = trasforma(dati.decode("utf-8")).encode("utf-8")
            zo.writestr(it, dati)

def converti_pdf(sorgente: Path, tmp: Path) -> Path:
    copia = tmp / ("scheda" + sorgente.suffix.lower())
    shutil.copy2(sorgente, copia)  # lavora su una copia: l'originale non si tocca
    pdf = _soffice_pdf(copia, tmp)
    if copia.suffix != ".xlsx":
        return pdf
    with fitz.open(pdf) as d:
        pagine = len(d)
        # anche su 2 pagine il salto puo cadere nel posto sbagliato: il controllo peso comincia gia sul fronte
        salto_sbagliato = pagine >= 2 and re.search(r"MR\s*08\.16", d[0].get_text(), re.I) is not None \
            and re.search(r"MR\s*08\.12", d[0].get_text(), re.I) is not None
    if pagine <= PAGINE_ATTESE and not salto_sbagliato:
        return pdf
    # troppe pagine: di solito LibreOffice usa caratteri un filo diversi da Excel e l'ultima riga
    # scivola su un foglio in piu. Riprovo con "adatta a 1 pagina" su ogni foglio (solo sulla copia).
    try:
        with zipfile.ZipFile(copia) as zi:
            fogli = _fogli_visibili(zi)
            fogli_xml = [n for n in zi.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]
            salto = None
            if fogli == 1 and len(fogli_xml) == 1:
                # scheda e controllo peso nello stesso foglio: salto pagina prima di CONTROLLO PESO
                salto = _riga_controllo_peso(zi, zi.read(fogli_xml[0]).decode("utf-8"))

        def prova(nome, trasforma):
            dest = tmp / f"{nome}.xlsx"
            _riscrivi(copia, dest, fogli_xml, trasforma)
            out = _soffice_pdf(dest, tmp)
            with fitz.open(out) as d:
                ok = len(d) == 2 and re.search(r"CONTROLLO\s+(DEL\s+)?PESO|MR\s*08\.16", d[1].get_text(), re.I) is not None \
                    and re.search(r"MR\s*08\.16", d[0].get_text(), re.I) is None
                return out, len(d), ok

        if salto:
            # 1) adatta in larghezza; 2) se una parte e ancora troppo alta, scala fissa via via piu piccola
            out, n2, ok = prova("adattata", lambda x: _adatta_foglio(x, 0, salto))
            if ok:
                log.info("  %s: %d pagine -> 2 con salto pagina prima di CONTROLLO PESO (riga %d)", sorgente.name, pagine, salto)
                return out
            for scala in (95, 90, 85, 80, 75, 70, 65, 60):
                out, n2, ok = prova(f"scala{scala}", lambda x, sc=scala: _scala_foglio(x, sc, salto))
                if ok:
                    log.info("  %s: %d pagine -> 2 con salto pagina prima di CONTROLLO PESO (riga %d) e scala %d%%", sorgente.name, pagine, salto, scala)
                    return out
            log.warning("  %s: non entra in 2 pagine nemmeno al 60%%, tengo la versione normale", sorgente.name)
        elif fogli >= 2:
            out, n2, _ = prova("adattata", _adatta_foglio)
            if n2 == fogli and n2 <= PAGINE_ATTESE:
                log.info("  %s: %d pagine -> %d adattando ogni foglio a una pagina", sorgente.name, pagine, n2)
                return out
            log.warning("  %s: adattata viene %d pagine con %d fogli, tengo la versione normale", sorgente.name, n2, fogli)
        else:
            log.warning("  %s: non trovo dove inizia il controllo peso (fogli visibili %d), tengo la versione normale", sorgente.name, fogli)
    except Exception as e:
        log.warning("  adattamento non riuscito su %s: %s", sorgente.name, e)
    return pdf

def titolo_bello(s):
    piccole = {"di", "da", "del", "della", "e", "con", "al", "alla", "in"}
    parole = s.strip().title().split()
    t = " ".join(w.lower() if i and w.lower() in piccole else w for i, w in enumerate(parole))
    return re.sub(r"([aeiouAEIOU])'(?=\s|$)", lambda m: {"a": "à", "e": "è", "i": "ì", "o": "ò", "u": "ù"}[m.group(1).lower()], t)

def riga_titolo(pagina):
    """Riga del titolo della scheda: "COD. 1234 NOME..." oppure, se manca "COD.", "1234 NOME..."
    purche stia sopra "LOTTO DI PRODUZIONE" (sotto ci sono le righe degli ingredienti, anche loro col codice)."""
    righe = []
    for b in pagina.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            t = re.sub(r"\s+", " ", "".join(sp["text"] for sp in l["spans"])).strip()
            if t: righe.append((l["bbox"][1], t))
    righe.sort()
    lotto = min((y for y, t in righe if re.search(r"LOTTO\s+DI\s+PRODUZIONE", t, re.I)), default=None)
    con_cod = [t for y, t in righe if re.match(r"COD\.?\s*\d{3,6}\s*[-\u2013.:]?\s*\S", t, re.I)]
    if con_cod:
        return con_cod[0]
    if lotto is not None:
        senza = [t for y, t in righe if y < lotto and re.match(r"\d{3,6}\s*[-\u2013.:]?\s*[A-Za-z]", t)]
        if senza:
            return senza[-1]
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
    m = re.match(r"(?:COD\.?\s*)?(\d{3,6})\s*[-\u2013.:]?\s*(.+)", riga_titolo(doc[0]) if len(doc) else "", re.I)
    if m:
        cod, resto = m.group(1), m.group(2).strip()
        nome, fmt = separa_formato(resto)
    nome = titolo_bello(nome) if nome else titolo_bello(Path(nome_file).stem.replace("_", " "))
    rev = re.search(r"Revisione\s*\d+\s*del\s*(\d{1,2}/\d{1,2}/\d{2,4})", tutto, re.I)
    pagine = []
    for i, p in enumerate(doc):
        t = p.get_text().upper()
        mr = re.search(r"MR\s*\d+\.\d+", t)
        if re.search(r"MR\s*08\.12", t) or "TRACCIABILIT" in t: tit = "Tracciabilità"
        elif re.search(r"MR\s*08\.16", t) or re.search(r"CONTROLLO\s+(DEL\s+)?PESO", t): tit = "Controllo peso"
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
        if vecchio and vecchio["mtime"] == info["mtime"] and vecchio["size"] == info["size"] \
                and not ((vecchio.get("npag", 0) > PAGINE_ATTESE or (vecchio.get("pagine") or [{}])[0].get("t") == "Controllo peso")
                         and vecchio.get("adatta", 0) < VERSIONE_ADATTA) \
                and not (not vecchio.get("cod") and vecchio.get("vcod", 0) < VERSIONE_CODICE):
            continue
        ident = hashlib.sha1(rel.lower().encode("utf-8")).hexdigest()[:12]
        try:
            with tempfile.TemporaryDirectory() as t:
                pdf = converti_pdf(CARTELLA / rel, Path(t))
                doc = fitz.open(pdf)
                dati = leggi_dati(doc, rel)
                imgs = anteprime(doc)
                versione = f"{info['mtime']}.{VERSIONE_ADATTA}"
                dest.metti(f"schede/{ident}/scheda.pdf", pdf.read_bytes(), "application/pdf")
                for i, b in enumerate(imgs):
                    dest.metti(f"schede/{ident}/p{i + 1}.webp", b, "image/webp")
                for i in range(len(imgs), (vecchio or {}).get("npag", 0)):
                    dest.togli(f"schede/{ident}/p{i + 1}.webp")
                doc.close()
            parti = Path(rel).parts
            noti[rel] = {**info, "id": ident, "npag": len(imgs), "v": versione, "adatta": VERSIONE_ADATTA, "vcod": VERSIONE_CODICE,
                         "cartella": titolo_bello(parti[0]) if len(parti) > 1 else "Generali",
                         "file": Path(rel).name, "aggiornata": datetime.fromtimestamp(info["mtime"]).strftime("%d/%m/%Y"),
                         **dati}
            cambiati += 1
            log.info("Caricata: %s (%s %s)", rel, dati["cod"], dati["nome"])
            if len(imgs) > PAGINE_ATTESE:
                log.warning("ATTENZIONE: %s viene su %d pagine invece di %d (controllare margini o area di stampa)", rel, len(imgs), PAGINE_ATTESE)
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

# ---------- stampa diretta ----------
def stampa_pdf(pdf: Path, copie):
    """Stampa N copie dell'intera scheda: fronte retro se ha piu pagine (scheda + controllo peso), solo fronte se ne ha una."""
    sumatra = trova_sumatra()
    if not sumatra:
        raise RuntimeError("SumatraPDF non trovato")
    if isinstance(copie, list):  # compatibilita con richieste vecchie
        copie = max(copie) if copie else 1
    n = max(1, min(20, int(copie)))
    lati = FRONTE_RETRO if len(fitz.open(pdf)) > 1 else ",simplex"
    subprocess.run([sumatra, "-print-to", STAMPANTE, "-print-settings", f"{n}x,monochrome,fit{lati}", "-silent", str(pdf)],
                   check=True, timeout=180, capture_output=True)

def segnala_pc(dest):
    pronta = bool(STAMPANTE and trova_sumatra())
    dest.metti("pc.json", json.dumps({"ultimo": int(time.time() * 1000), "stampa": pronta}).encode(), "application/json")

def lavori_in_stampante():
    """Quanti lavori ci sono nella coda di Windows della stampante (None se non si riesce a leggerla)."""
    if os.name != "nt":
        return None
    nome = STAMPANTE.replace("'", "''")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-Command",
                            f"(Get-PrintJob -PrinterName '{nome}' -ErrorAction Stop | Measure-Object).Count"],
                           capture_output=True, text=True, timeout=30, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return int(r.stdout.strip()) if r.returncode == 0 and r.stdout.strip().isdigit() else None
    except Exception:
        return None

SECONDI_ATTESA_STAMPANTE = 90  # oltre: la stampante non ha preso il foglio (spenta, in errore, carta finita...)

def controlla_coda(dest):
    if not STAMPANTE:
        return
    for chiave in sorted(dest.elenco("coda/")):
        try:
            lavoro = json.loads(dest.leggi(chiave) or b"{}")
        except Exception:
            continue
        eta_ore = (time.time() * 1000 - lavoro.get("creata", 0)) / 3600000
        if lavoro.get("stato") == "attesa_stampante" and eta_ore <= 12:
            # gia mandata a Windows: controllo se nel frattempo la stampante l'ha presa
            n = lavori_in_stampante()
            if n is not None and n <= lavoro.get("prima", 0):
                lavoro.update(stato="stampata", fatta=int(time.time() * 1000))
                dest.metti(chiave, json.dumps(lavoro).encode(), "application/json")
                log.info("Stampata (dopo attesa) scheda %s", lavoro.get("id"))
            continue
        if lavoro.get("stato") != "in_coda":
            if eta_ore > 24: dest.togli(chiave)  # pulizia delle richieste vecchie
            continue
        if eta_ore > 12:  # richiesta troppo vecchia: non stampare a sorpresa
            lavoro.update(stato="scaduta"); dest.metti(chiave, json.dumps(lavoro).encode(), "application/json"); continue
        try:
            dati = dest.leggi(f"schede/{lavoro['id']}/scheda.pdf")
            if not dati: raise RuntimeError("scheda non trovata")
            prima = lavori_in_stampante()
            with tempfile.TemporaryDirectory() as t:
                pdf = Path(t) / "scheda.pdf"; pdf.write_bytes(dati)
                stampa_pdf(pdf, lavoro.get("copie", 1))
            if prima is None:  # coda di Windows non leggibile: mi fido dell'invio
                lavoro.update(stato="stampata", fatta=int(time.time() * 1000))
            else:
                lavoro.update(stato="inviata", prima=prima)
                dest.metti(chiave, json.dumps(lavoro).encode(), "application/json")
                fine = time.time() + SECONDI_ATTESA_STAMPANTE
                while time.time() < fine:
                    time.sleep(4)
                    n = lavori_in_stampante()
                    if n is not None and n <= prima:
                        lavoro.update(stato="stampata", fatta=int(time.time() * 1000)); break
                else:
                    lavoro.update(stato="attesa_stampante")
                    log.warning("La stampante non ha ancora preso la scheda %s: resta nella coda di Windows", lavoro["id"])
            if lavoro["stato"] == "stampata":
                log.info("Stampata scheda %s (%s copie) su %s", lavoro["id"], lavoro.get("copie"), STAMPANTE)
        except Exception as e:
            lavoro.update(stato="errore", messaggio=str(e)[:200])
            log.error("Stampa non riuscita per %s: %s", chiave, e)
        dest.metti(chiave, json.dumps(lavoro).encode(), "application/json")


def main():
    dest = Locale(PROVA_LOCALE) if PROVA_LOCALE else Cloudflare()
    una = "--una-volta" in sys.argv
    if not una:
        # una sola copia alla volta: evita doppi caricamenti e doppie stampe
        import socket
        global _SENTINELLA
        _SENTINELLA = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            _SENTINELLA.bind(("127.0.0.1", 47613))
        except OSError:
            log.info("Sincronizzazione gia in esecuzione, esco")
            return
    log.info("Avvio sincronizzazione schede da %s", CARTELLA)
    if STAMPANTE:
        log.info("Stampa diretta attiva su: %s (SumatraPDF: %s)", STAMPANTE, trova_sumatra() or "NON TROVATO")
    prossimo_giro = prossimo_segnale = 0
    while True:
        ora = time.time()
        if ora >= prossimo_segnale:
            try: segnala_pc(dest)
            except Exception as e: log.warning("Segnale al server non riuscito: %s", e)
            prossimo_segnale = ora + 120
        try: controlla_coda(dest)
        except Exception as e: log.warning("Controllo stampe non riuscito: %s", e)
        if ora >= prossimo_giro:
            try: giro(dest)
            except Exception as e: log.exception("Giro non riuscito: %s", e)
            prossimo_giro = time.time() + MINUTI * 60
        if una: break
        time.sleep(SECONDI_CODA)

if __name__ == "__main__":
    main()
