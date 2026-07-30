@echo off
echo ============================================
echo  Exact Online XML Converter - Build Script
echo ============================================
echo.

REM Installeer afhankelijkheden
echo [1/3] Installeren van Python-afhankelijkheden...
pip install -r requirements.txt
pip install pyinstaller
echo.

REM Bouw de standalone .exe
echo [2/3] Bouwen van ExactXMLConverter.exe...
pyinstaller ^
    --onefile ^
    --windowed ^
    --name "ExactXMLConverter" ^
    --add-data "." ^
    main.py
echo.

echo [3/3] Klaar!
echo.
echo De applicatie staat in:  dist\ExactXMLConverter.exe
echo Kopieer dit bestand naar de klant - geen installatie nodig.
echo.
pause
