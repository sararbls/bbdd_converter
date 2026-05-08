#!/bin/bash
echo "Instalando dependencias..."
pip install pyqt6 pandas openpyxl pyinstaller

echo ""
echo "Generando ejecutable..."
pyinstaller --onefile --windowed --name "BBDD Converter" --add-data "main.py:." app.py

echo ""
echo "Listo. El ejecutable está en la carpeta dist/"
