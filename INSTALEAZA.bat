@echo off
chcp 65001 >nul
echo ============================================
echo  INSTALARE VERIFICARE STATUS EXPORTURI
echo ============================================
echo.

cd /d "%~dp0"

echo Pasul 1: Creez fișierul Excel...
cscript //nologo CreeazaAplicatia.vbs

echo.
echo ============================================
echo  PAȘI MANUALI NECESARI:
echo ============================================
echo.
echo 1. Deschide fișierul: VerificareExporturi.xls
echo.
echo 2. Dacă apare avertisment de securitate pentru
echo    macro-uri, click pe "Enable Content" sau
echo    "Activează conținutul"
echo.
echo 3. Apasă Alt+F11 pentru a deschide VBA Editor
echo.
echo 4. În panoul din stânga, click dreapta pe
echo    "VBAProject" apoi Insert -^> Module
echo.
echo 5. Deschide fișierul VerificareExporturi.vba
echo    cu Notepad, copiază tot (Ctrl+A, Ctrl+C)
echo    și lipește în VBA Editor (Ctrl+V)
echo.
echo 6. Închide VBA Editor (Alt+Q)
echo.
echo 7. Apasă Alt+F8, selectează "CreeazaButoane"
echo    și click Run
echo.
echo 8. Salvează fișierul (Ctrl+S)
echo.
echo ============================================
echo.
pause
