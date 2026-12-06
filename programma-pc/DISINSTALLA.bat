@echo off
schtasks /End /TN "Magrini Schede Produzione" >nul 2>nul
schtasks /Delete /TN "Magrini Schede Produzione" /F >nul 2>nul
del "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Magrini Schede Produzione.lnk" >nul 2>nul
echo  Avvio automatico rimosso. La sincronizzazione si ferma al prossimo riavvio del PC. Puoi cancellare questa cartella.
pause
