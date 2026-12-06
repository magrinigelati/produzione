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
for /f "delims=" %%i in ('python -c "import sys,os;print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))"') do set "PYW=%%i"
if not exist "%PYW%" (echo  ERRORE: pythonw.exe non trovato in "%PYW%". & pause & exit /b 1)
echo  Uso: %PYW%
echo  Creo l avvio automatico all accensione...
schtasks /End /TN "Magrini Schede Produzione" >nul 2>nul
schtasks /Delete /TN "Magrini Schede Produzione" /F >nul 2>nul
set "LNK=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\Magrini Schede Produzione.lnk"
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:LNK);$s.TargetPath=$env:PYW;$s.Arguments='\"%~dp0sincronizza_schede.py\"';$s.WorkingDirectory='%~dp0';$s.Save()" || (echo  ERRORE nella creazione dell avvio automatico. & pause & exit /b 1)
if not exist "%LNK%" (echo  ERRORE: avvio automatico non creato. & pause & exit /b 1)
echo  Avvio la sincronizzazione in background...
start "" "%PYW%" "%~dp0sincronizza_schede.py"
echo.
echo  Fatto. La sincronizzazione parte da sola a ogni accensione del PC.
echo  Il registro delle operazioni e in sincronizza.log in questa cartella.
echo.
pause
