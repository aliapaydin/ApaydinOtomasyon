@echo off
rem Apaydin Otomasyon - kurulum baslatici. Cift tiklayin.
if not exist "%~dp0_kurulum\Kurulum.ps1" (
    echo.
    echo   Once zip dosyasini bir klasore cikarin:
    echo   Zip'e sag tiklayin ^> Tumunu ayikla, sonra cikan klasordeki KURULUM.bat'i calistirin.
    echo.
    pause
    exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0_kurulum\Kurulum.ps1"
