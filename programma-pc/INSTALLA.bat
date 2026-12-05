@echo off
chcp 65001 >nul
title Magrini - Installazione sincronizzazione schede
cd /d "%~dp0"
echo.
echo  Installazione sincronizzazione schede di produzione
echo  ---------------------------------------------------
where python >nul 2>nul || (echo  ERRORE: Python non trovato. Installa Python da python.org spuntando "Add python.exe to PATH". & pause & exit /b 1)
if not exist "C:\Program Files\LibreOffice\program\soffice.exe" (echo  ATTENZIONE: LibreOffice non trovato nel percorso standard. Installalo da libreoffice.org oppure correggi il percorso in config.ini.)
echo  Installo i componenti Python...
python -m pip install --upgrade --quiet pymupdf pillow requests || (echo  ERRORE nell installazione dei componenti. & pause & exit /b 1)
for /f "delims=" %%i in ('where pythonw') do (set "PYW=%%i" & goto :trovato)
:trovato
echo  Creo l avvio automatico all accensione...
schtasks /Create /TN "Magrini Schede Produzione" /TR "\"%PYW%\" \"%~dp0sincronizza_schede.py\"" /SC ONLOGON /RL LIMITED /F >nul
schtasks /Run /TN "Magrini Schede Produzione" >nul
echo.
echo  Fatto. La sincronizzazione parte da sola a ogni accensione del PC.
echo  Il registro delle operazioni e in sincronizza.log in questa cartella.
echo.
pause
