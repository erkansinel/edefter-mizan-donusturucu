@echo off
chcp 65001 >nul
setlocal
title E-Defter Mizan Dönüştürücü
cd /d "%~dp0"

set "VPY=%~dp0.venv\Scripts\python.exe"
if not exist "%VPY%" (
    echo Python ortamı bulunamadı. Önce kurulum.bat dosyasını çalıştırın.
    pause
    exit /b 1
)

"%VPY%" "%~dp0edefter_mizan_donusturucu.py" %*
set "SONUC=%ERRORLEVEL%"
if "%SONUC%"=="0" start "" "%~dp0output_excel"
echo.
pause
exit /b %SONUC%
