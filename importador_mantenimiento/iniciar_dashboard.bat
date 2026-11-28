@echo off
cd /d "%~dp0"
python servidor_dashboard.py
if errorlevel 1 (
  echo.
  echo No se pudo ejecutar Python. Instala Python 3 o ejecuta:
  echo   py servidor_dashboard.py
  pause
)
