@echo off
schtasks /End /TN "Magrini Schede Produzione" >nul 2>nul
schtasks /Delete /TN "Magrini Schede Produzione" /F
echo  Avvio automatico rimosso. Puoi cancellare questa cartella.
pause
