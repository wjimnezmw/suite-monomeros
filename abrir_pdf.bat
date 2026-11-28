@echo off
:: 1. Intenta con la versión moderna de 64 bits (Acrobat.exe)
where Acrobat.exe >nul 2>nul
if %errorlevel% equ 0 (
    start Acrobat.exe /A "pagemode=FullScreen" "\\mcvbaqdc01\Tapiz\AceptarActivosAccesoriosINVTIC.pdf"
    exit
)

:: 2. Si no lo encuentra, intenta con la versión clásica de 32 bits (AcroRd32.exe)
where AcroRd32.exe >nul 2>nul
if %errorlevel% equ 0 (
    start AcroRd32.exe /A "pagemode=FullScreen" "\\mcvbaqdc01\Tapiz\AceptarActivosAccesoriosINVTIC.pdf"
    exit
)

:: 3. Si ninguno de los anteriores existe, abre con el programa predeterminado (Navegador/Edge)
start "" "\\mcvbaqdc01\Tapiz\AceptarActivosAccesoriosINVTIC.pdf"
exit
