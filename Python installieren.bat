@echo off
rem Installiert Python 3.14 fuer alle Benutzer plus pymupdf, zxing-cpp, numpy
rem (fuer radiologie_lesen.py im BMP-Scanner). Als Administrator ausfuehren.
net session >nul 2>&1 || (echo Bitte per Rechtsklick "Als Administrator ausfuehren". & pause & exit /b 1)

set PY=C:\Program Files\Python314\python.exe
if not exist "%PY%" (
  winget install -e --id Python.Python.3.14 --scope machine --silent --accept-package-agreements --accept-source-agreements --override "/quiet InstallAllUsers=1 PrependPath=1 Include_test=0"
)
if not exist "%PY%" (echo Python-Installation fehlgeschlagen. & pause & exit /b 1)

"%PY%" -m pip install --upgrade pip
"%PY%" -m pip install --upgrade pymupdf zxing-cpp numpy
"%PY%" -c "import pymupdf, zxingcpp, numpy; print('OK - Python-Pakete fuer BMP-Scanner bereit')"

echo.
echo MySQL-ODBC-Treiber vorhanden (32 oder 64 bit genuegt)?
powershell -NoProfile -Command "Get-OdbcDriver | Where-Object Name -like '*MySQL*' | ForEach-Object { $_.Name + ' (' + $_.Platform + ')' }"
echo (Leer = fehlt: MySQL Connector/ODBC installieren, 32 bit wie fuer dateilese.exe reicht.)
echo.
echo Danach BMP-Scanner neu starten.
pause
