@echo off
cd /d "%~dp0"
py -3 src\main.py
if errorlevel 1 (
  echo.
  echo Nao foi possivel iniciar. Execute primeiro INSTALAR_E_CRIAR_EXE.bat
  pause
)
