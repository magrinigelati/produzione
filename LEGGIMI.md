# Schede di produzione - Magrini

App per il reparto produzione: visualizza e stampa le schede di tracciabilità e controllo peso.

- `index.html`: l'app (pubblicata su magrinigelati.it/produzione)
- `worker/worker.js`: funzione Cloudflare (PIN, elenco schede, file da R2, caricamenti dal PC)
- `wrangler.toml`: configurazione della funzione (archivio R2 `schede-produzione`)
- `.github/workflows/pubblica-funzione.yml`: pubblica la funzione su Cloudflare a ogni modifica

Segreti del repository (Settings > Secrets and variables > Actions):
`CLOUDFLARE_API_TOKEN`, `CLOUDFLARE_ACCOUNT_ID`, `PIN_REPARTO`, `CHIAVE_SYNC`.

Il programma di sincronizzazione gira sul PC dell'ufficio e legge in sola lettura
`\\192.168.44.10\magrini\SCHEDE DI PRODUZIONE`.
