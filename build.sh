#!/bin/bash
# Build script voor Linux/Mac – maakt een standalone binary of een mail-klare zip

echo "============================================"
echo " Exact Online XML Converter - Build Script"
echo "============================================"
echo

# Optie A: standalone binary met PyInstaller
echo "[1/3] Installeren van afhankelijkheden..."
pip3 install -r requirements.txt
pip3 install pyinstaller
echo

echo "[2/3] Bouwen van standalone binary..."
pyinstaller \
    --onefile \
    --windowed \
    --name "ExactXMLConverter" \
    main.py
echo

# Optie B: mail-klare zip met bronbestanden
echo "[3/3] Aanmaken van mail-klare zip (ExactXMLConverter.zip)..."
zip -j ExactXMLConverter.zip \
    main.py \
    converter.py \
    validator.py \
    requirements.txt \
    README_INSTALLATIE.txt 2>/dev/null || \
zip -j ExactXMLConverter.zip \
    main.py \
    converter.py \
    validator.py \
    requirements.txt

echo
echo "Klaar!"
echo
echo "  Binary (Linux):  dist/ExactXMLConverter"
echo "  Mail-klare zip:  ExactXMLConverter.zip"
echo
echo "Voor een Windows .exe: run build.bat op een Windows-pc."
