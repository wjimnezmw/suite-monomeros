@echo off
REM ============================================================================
REM OBLIGATORIO en equipos de dominio con unidad V: (red):
REM Use ESTE archivo para abrir la Suite. NO haga doble clic en el .vbs grande:
REM Windows bloquea "Acceso denegado" al ejecutar .vbs desde rutas de red.
REM ============================================================================
chcp 65001 >nul 2>&1
set "SUITE_SRC=%~dp0"
set "SUITE_MONOMEROS_ROOT=%~dp0"
if "%SUITE_MONOMEROS_ROOT:~-1%"=="\" set "SUITE_MONOMEROS_ROOT=%SUITE_MONOMEROS_ROOT:~0,-1%"
set "SUITE_VBS_NAME=Suite_TI_Monomeros_v2_CB.vbs"
set "SUITE_VBS=%TEMP%\Suite_Monomeros_run_%USERNAME%.vbs"

if not exist "%SUITE_SRC%%SUITE_VBS_NAME%" (
  echo No se encuentra el archivo:
  echo %SUITE_SRC%%SUITE_VBS_NAME%
  pause
  exit /b 1
)

copy /Y "%SUITE_SRC%%SUITE_VBS_NAME%" "%SUITE_VBS%" >nul
if errorlevel 1 (
  echo No se pudo copiar el script a TEMP. Revise permisos de lectura en la carpeta de red.
  echo Origen: %SUITE_SRC%
  pause
  exit /b 1
)

if exist "%SUITE_SRC%Suite_Soporte.vbs" (
  set "SUITE_SOPORTE_RUN=%TEMP%\Suite_Monomeros_Soporte_%USERNAME%.vbs"
  copy /Y "%SUITE_SRC%Suite_Soporte.vbs" "%SUITE_SOPORTE_RUN%" >nul
) else (
  set "SUITE_SOPORTE_RUN="
)

REM Ejecutar copia LOCAL (%%TEMP%%). SUITE_MONOMEROS_ROOT ya esta definida para este proceso
REM y la hereda wscript (rutas a BAT, logo y .ps1 en V:\).
wscript //nologo "%SUITE_VBS%"
exit /b %ERRORLEVEL%
