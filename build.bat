@echo off
echo Instalando dependencias...
pip install pyqt6 pandas openpyxl pyinstaller

echo.
echo Generando ejecutable...
pyinstaller --onefile --windowed --name "BBDD Converter" --icon "bbdd_converter.ico" --add-data "main.py;." --add-data "bbdd_converter.ico;." app.py

echo.
echo Listo. El ejecutable esta en la carpeta dist/
pause
