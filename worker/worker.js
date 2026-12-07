// Magrini - Schede di produzione: funzione Cloudflare Worker
// Binding richiesti: SCHEDE (bucket R2 "schede-produzione")
// Segreti: PIN_HASH (sha256 esadecimale di "magrini-produzione:" + PIN), SYNC_KEY, TOKEN_SECRET
// Variabile: ORIGINI (es. "https://magrinigelati.it,https://www.magrinigelati.it,https://magrinigelati.github.io")

const DURATA_TOKEN = 30 * 24 * 3600; // 30 giorni, poi si rimette il PIN

export default {
  async fetch(req, env) {
    const url = new URL(req.url);
    const cors = corsHeaders(req, env);
    if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
    try {
      const p = url.pathname;
      if (p === "/api/login" && req.method === "POST") return await login(req, env, cors);
      if (p === "/api/schede" && req.method === "GET") {
        if (!(await tokenValido(bearer(req), env))) return json({ errore: "accesso" }, 401, cors);
        const obj = await env.SCHEDE.get("index.json");
        const indice = obj ? await obj.json() : { schede: [] };
        const arch = await leggiArchivio(env);
        for (const sc of indice.schede || []) if (arch[sc.id]) sc.arch = arch[sc.id];
        return new Response(JSON.stringify(indice), { headers: { ...cors, "content-type": "application/json", "cache-control": "no-store" } });
      }
      if (p === "/api/archivia" && req.method === "POST") {
        // archivia o ripristina una scheda: la nasconde dall'elenco per tutti, il file sul server non si tocca
        if (!(await tokenValido(bearer(req), env))) return json({ errore: "accesso" }, 401, cors);
        const { id, archivia } = await req.json().catch(() => ({}));
        if (!/^[a-f0-9]{12}$/.test(id || "")) return json({ errore: "scheda" }, 400, cors);
        if (!(await env.SCHEDE.head(`schede/${id}/scheda.pdf`))) return json({ errore: "scheda" }, 404, cors);
        const arch = await leggiArchivio(env);
        if (archivia) arch[id] = Date.now(); else delete arch[id];
        await env.SCHEDE.put("archiviate.json", JSON.stringify(arch), { httpMetadata: { contentType: "application/json" } });
        return json({ ok: true, id, arch: arch[id] || null }, 200, cors);
      }
      if (p.startsWith("/api/file/") && req.method === "GET") {
        if (!(await tokenValido(url.searchParams.get("t"), env))) return new Response("accesso negato", { status: 401, headers: cors });
        const key = decodeURIComponent(p.slice("/api/file/".length));
        if (!key.startsWith("schede/")) return new Response("non trovato", { status: 404, headers: cors });
        const obj = await env.SCHEDE.get(key);
        if (!obj) return new Response("non trovato", { status: 404, headers: cors });
        const h = new Headers(cors);
        obj.writeHttpMetadata(h);
        h.set("cache-control", "private, max-age=3600");
        if (key.endsWith(".pdf")) h.set("content-disposition", 'inline; filename="' + key.split("/").pop() + '"');
        return new Response(obj.body, { headers: h });
      }
      if (p === "/api/stato" && req.method === "GET") {
        if (!(await tokenValido(bearer(req), env))) return json({ errore: "accesso" }, 401, cors);
        const pc = await env.SCHEDE.get("pc.json");
        return new Response(pc ? pc.body : '{"stampa":false,"ultimo":0}', { headers: { ...cors, "content-type": "application/json", "cache-control": "no-store" } });
      }
      if (p === "/api/stampa" && req.method === "POST") {
        if (!(await tokenValido(bearer(req), env))) return json({ errore: "accesso" }, 401, cors);
        const { id, copie } = await req.json().catch(() => ({}));
        // copie dell'intera scheda (fronte: scheda, retro: controllo peso)
        const n = Math.max(1, Math.min(20, parseInt(copie, 10) || 1));
        if (typeof id !== "string" || !/^[a-f0-9]{12}$/.test(id)) return json({ errore: "scheda" }, 400, cors);
        if (!(await env.SCHEDE.head(`schede/${id}/scheda.pdf`))) return json({ errore: "scheda" }, 404, cors);
        const lavoro = Date.now().toString(36) + "-" + crypto.randomUUID().slice(0, 8);
        const dati = { lavoro, id, copie: n, creata: Date.now(), stato: "in_coda" };
        await env.SCHEDE.put(`coda/${lavoro}.json`, JSON.stringify(dati), { httpMetadata: { contentType: "application/json" } });
        return json(dati, 200, cors);
      }
      if (p.startsWith("/api/stampa/") && req.method === "GET") {
        if (!(await tokenValido(bearer(req), env))) return json({ errore: "accesso" }, 401, cors);
        const lavoro = p.slice("/api/stampa/".length);
        if (!/^[a-z0-9-]{6,40}$/.test(lavoro)) return json({ errore: "lavoro" }, 400, cors);
        const obj = await env.SCHEDE.get(`coda/${lavoro}.json`);
        return new Response(obj ? obj.body : '{"stato":"sconosciuto"}', { headers: { ...cors, "content-type": "application/json", "cache-control": "no-store" } });
      }
      if (p.startsWith("/api/sync")) return await sync(req, env, url, cors);
      return new Response("Magrini produzione", { headers: cors });
    } catch (e) {
      return json({ errore: "interno" }, 500, cors);
    }
  },
};

async function login(req, env, cors) {
  const { pin } = await req.json().catch(() => ({}));
  const ok = typeof pin === "string" && /^\d{4,8}$/.test(pin) && (await sha256("magrini-produzione:" + pin)) === env.PIN_HASH;
  if (!ok) {
    await new Promise((r) => setTimeout(r, 1500)); // rallenta i tentativi a vuoto
    return json({ errore: "pin" }, 401, cors);
  }
  const exp = Math.floor(Date.now() / 1000) + DURATA_TOKEN;
  const token = exp + "." + (await hmac(String(exp), env.TOKEN_SECRET));
  return json({ token, exp }, 200, cors);
}

async function sync(req, env, url, cors) {
  const chiave = req.headers.get("x-sync-key") || "";
  if (!env.SYNC_KEY || !(await uguali(chiave, env.SYNC_KEY))) return json({ errore: "chiave" }, 401, cors);
  const key = decodeURIComponent(url.pathname.replace(/^\/api\/sync\/?/, ""));
  if (req.method === "GET" && key === "") {
    // elenco degli oggetti (con prefisso facoltativo, es. ?prefisso=coda/)
    const prefix = url.searchParams.get("prefisso") || undefined;
    const out = []; let cursor;
    do { const l = await env.SCHEDE.list({ prefix, cursor, limit: 1000 }); l.objects.forEach((o) => out.push(o.key)); cursor = l.truncated ? l.cursor : undefined; } while (cursor);
    return json({ chiavi: out }, 200, cors);
  }
  if (!(key === "index.json" || key === "pc.json" || key.startsWith("schede/") || key.startsWith("coda/"))) return json({ errore: "percorso" }, 400, cors);
  if (req.method === "GET") {
    const obj = await env.SCHEDE.get(key);
    if (!obj) return json({ errore: "non trovato" }, 404, cors);
    const h = new Headers(cors); obj.writeHttpMetadata(h);
    return new Response(obj.body, { headers: h });
  }
  if (req.method === "PUT") {
    const tipo = req.headers.get("content-type") || "application/octet-stream";
    await env.SCHEDE.put(key, req.body, { httpMetadata: { contentType: tipo } });
    return json({ ok: true }, 200, cors);
  }
  if (req.method === "DELETE") { await env.SCHEDE.delete(key); return json({ ok: true }, 200, cors); }
  return json({ errore: "metodo" }, 405, cors);
}

function corsHeaders(req, env) {
  const origin = req.headers.get("origin") || "";
  const ammesse = (env.ORIGINI || "").split(",").map((s) => s.trim()).filter(Boolean);
  const h = { "access-control-allow-headers": "authorization, content-type, x-sync-key", "access-control-allow-methods": "GET, POST, PUT, DELETE, OPTIONS", vary: "origin" };
  if (ammesse.includes(origin)) h["access-control-allow-origin"] = origin;
  return h;
}
async function leggiArchivio(env) {
  const o = await env.SCHEDE.get("archiviate.json");
  try { return o ? await o.json() : {}; } catch { return {}; }
}
const json = (o, s, h) => new Response(JSON.stringify(o), { status: s, headers: { ...h, "content-type": "application/json" } });
const bearer = (req) => (req.headers.get("authorization") || "").replace(/^Bearer\s+/i, "");
const hex = (b) => [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, "0")).join("");
async function sha256(s) { return hex(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s))); }
async function hmac(msg, segreto) {
  const k = await crypto.subtle.importKey("raw", new TextEncoder().encode(segreto), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  return hex(await crypto.subtle.sign("HMAC", k, new TextEncoder().encode(msg)));
}
async function uguali(a, b) { return (await sha256(a)) === (await sha256(b)); }
async function tokenValido(t, env) {
  if (!t || !env.TOKEN_SECRET) return false;
  const [exp, firma] = t.split(".");
  if (!exp || !firma || Number(exp) < Date.now() / 1000) return false;
  return (await hmac(exp, env.TOKEN_SECRET)) === firma;
}
