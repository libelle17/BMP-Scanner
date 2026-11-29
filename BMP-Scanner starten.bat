@echo off
REM Startet den BMP-Scanner (Honeywell im USB-Serial-Modus) minimiert.
REM Diese Datei und BMP-Scanner.ps1 muessen im selben Ordner liegen.
REM Ist kein 64-bit-MySQL-ODBC-Treiber installiert, laeuft er im 32-bit-PowerShell
REM (dann reicht der 32-bit-Treiber, den auch dateilese.exe braucht).
set PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe
reg query "HKLM\SOFTWARE\ODBC\ODBCINST.INI\ODBC Drivers" /reg:64 2>nul | find /i "MySQL" >nul || set PS=%SystemRoot%\SysWOW64\WindowsPowerShell\v1.0\powershell.exe
start "BMP-Scanner" /min "%PS%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0BMP-Scanner.ps1"
