@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo  Eseguo un giro di prova (le righe compaiono anche in sincronizza.log)...
python sincronizza_schede.py --una-volta
pause
