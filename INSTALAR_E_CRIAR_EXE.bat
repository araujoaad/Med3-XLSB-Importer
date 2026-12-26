@echo off
cd /d "%~dp0"
py -3 -m pip install --upgrade pip
py -3 -m pip install -r requirements.txt
py -3 -m PyInstaller --noconfirm --clean --onefile --windowed --name Med3Importer --add-data "config;config" src\main.py
echo.
echo Executavel criado em dist\Med3Importer.exe
pause
