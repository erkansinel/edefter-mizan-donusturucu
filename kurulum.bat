@echo off
chcp 65001 >nul
setlocal EnableExtensions EnableDelayedExpansion
title E-Defter Mizan Dönüştürücü - Kurulum

rem ===========================================================================
rem  E-Defter Mizan Dönüştürücü kurulumu
rem    1. Python 3 yoksa kurar (önce winget, olmazsa python.org'dan indirir)
rem    2. Programın dosyalarını GitHub'dan indirir
rem    3. Programa özel Python ortamı (.venv) kurup openpyxl'i yükler
rem    4. Masaüstüne "Mizan Dönüştürücü" kısayolu ekler
rem
rem  Kullanım:  kurulum.bat            -> C:\Programlarim\edefter-mizan-donusturucu
rem             kurulum.bat "D:\Klasor" -> başka bir klasöre kurar
rem  Tekrar çalıştırmak güvenlidir: program güncellenir, input_xml ve
rem  output_excel klasörlerindeki dosyalarınız silinmez.
rem ===========================================================================

set "HEDEF=C:\Programlarim\edefter-mizan-donusturucu"
if not "%~1"=="" set "HEDEF=%~f1"
set "DEPO_ZIP=https://github.com/erkansinel/edefter-mizan-donusturucu/archive/refs/heads/main.zip"
set "PY_SURUM=3.13.1"
set "PY_URL=https://www.python.org/ftp/python/%PY_SURUM%/python-%PY_SURUM%-amd64.exe"
set "GECICI=%TEMP%\edefter-kurulum-%RANDOM%"

echo.
echo  E-Defter Mizan Dönüştürücü kurulumu
echo  Kurulum klasörü: %HEDEF%
echo  ------------------------------------------------------------
echo.

rem --- 1. Python --------------------------------------------------------------
echo [1/4] Python kontrol ediliyor...
call :python_bul
if defined PY goto python_hazir

echo       Python bulunamadı, kuruluyor. Bu işlem birkaç dakika sürebilir.
where winget >nul 2>&1
if not errorlevel 1 (
    winget install --id Python.Python.3.13 -e --source winget --scope user --silent --accept-source-agreements --accept-package-agreements
    call :python_bul
)
if defined PY goto python_hazir

echo       winget ile kurulamadı, python.org'dan indiriliyor...
mkdir "%GECICI%" 2>nul
curl.exe -L -f -s -S -o "%GECICI%\python-kurulum.exe" "%PY_URL%"
if errorlevel 1 goto hata_indirme
"%GECICI%\python-kurulum.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_launcher=1 Include_test=0
call :python_bul
if not defined PY goto hata_python

:python_hazir
echo       Bulunan Python: %PY%
"%PY%" --version

rem --- 2. Program dosyaları ---------------------------------------------------
echo [2/4] Program dosyaları indiriliyor...
if exist "%HEDEF%\.git" (
    echo       Klasör bir git deposu, dosyalara dokunulmadı. Güncellemek için: git pull
    goto dosyalar_hazir
)
mkdir "%GECICI%" 2>nul
curl.exe -L -f -s -S -o "%GECICI%\program.zip" "%DEPO_ZIP%"
if errorlevel 1 goto hata_indirme
mkdir "%GECICI%\acilan" 2>nul
tar.exe -xf "%GECICI%\program.zip" -C "%GECICI%\acilan"
if errorlevel 1 goto hata_acma
set "KAYNAK="
for /d %%d in ("%GECICI%\acilan\*") do set "KAYNAK=%%d"
if not exist "%KAYNAK%\edefter_mizan_donusturucu.py" goto hata_acma
rem /E: alt klasörlerle kopyala. Hedefte fazladan olan dosyalar (kendi XML ve Excel'leriniz) silinmez.
robocopy "%KAYNAK%" "%HEDEF%" /E /NFL /NDL /NJH /NJS /NP >nul
if errorlevel 8 goto hata_kopyalama
echo       Dosyalar %HEDEF% klasörüne kopyalandı.

:dosyalar_hazir
rem İndirilen sürümde yoksa kurulum.bat'ın yanındaki çalıştırma dosyasını kullan
if not exist "%HEDEF%\calistir.bat" if exist "%~dp0calistir.bat" copy /y "%~dp0calistir.bat" "%HEDEF%\" >nul
if not exist "%HEDEF%\input_xml" mkdir "%HEDEF%\input_xml"
if not exist "%HEDEF%\output_excel" mkdir "%HEDEF%\output_excel"

rem --- 3. Python ortamı ve kütüphaneler ---------------------------------------
echo [3/4] Python ortamı ve kütüphaneler kuruluyor...
set "VPY=%HEDEF%\.venv\Scripts\python.exe"
if exist "%VPY%" (
    "%VPY%" -c "import sys" >nul 2>&1
    if errorlevel 1 rmdir /s /q "%HEDEF%\.venv"
)
if not exist "%VPY%" (
    "%PY%" -m venv "%HEDEF%\.venv"
    if errorlevel 1 goto hata_venv
)
set "PAKETLER=openpyxl"
if exist "%HEDEF%\requirements.txt" set "PAKETLER=-r "%HEDEF%\requirements.txt""
"%VPY%" -m pip install --disable-pip-version-check -q --upgrade %PAKETLER%
if errorlevel 1 goto hata_pip
"%VPY%" -c "import openpyxl" >nul 2>&1
if errorlevel 1 goto hata_pip
echo       openpyxl kuruldu.

rem --- 4. Masaüstü kısayolu ---------------------------------------------------
echo [4/4] Masaüstü kısayolu oluşturuluyor...
if defined EDEFTER_KISAYOL_YOK (echo       Atlandı.) & goto kisayol_tamam
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$m=[Environment]::GetFolderPath('Desktop'); $s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $m 'Mizan Dönüştürücü.lnk')); $s.TargetPath='%HEDEF%\calistir.bat'; $s.WorkingDirectory='%HEDEF%'; $s.Save()" >nul 2>&1
if errorlevel 1 (echo       Kısayol oluşturulamadı, calistir.bat dosyasını doğrudan kullanın.) else (echo       Masaüstüne "Mizan Dönüştürücü" kısayolu eklendi.)
:kisayol_tamam

if exist "%GECICI%" rmdir /s /q "%GECICI%"
echo.
echo  ------------------------------------------------------------
echo  KURULUM TAMAMLANDI
echo.
echo  Kullanım:
echo    1. Yevmiye defteri XML/ZIP dosyalarını şu klasöre koyun:
echo       %HEDEF%\input_xml
echo    2. Masaüstündeki "Mizan Dönüştürücü" kısayolunu ya da
echo       %HEDEF%\calistir.bat dosyasını çalıştırın.
echo    3. Excel dosyası %HEDEF%\output_excel klasörüne yazılır.
echo  ------------------------------------------------------------
echo.
pause
exit /b 0

rem ===========================================================================
:python_bul
rem Çalışan bir Python 3.8+ arar. Microsoft Store yönlendiricisi (WindowsApps\python.exe) sayılmaz.
set "PY="
for %%k in (
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%ProgramFiles%\Python313\python.exe"
    "%ProgramFiles%\Python312\python.exe"
    "%ProgramFiles%\Python311\python.exe"
) do if not defined PY if exist %%k call :python_dene %%k
if defined PY exit /b 0
for /f "delims=" %%p in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do if not defined PY call :python_dene "%%p"
if defined PY exit /b 0
for /f "delims=" %%p in ('where python 2^>nul') do if not defined PY call :python_dene "%%p"
exit /b 0

:python_dene
echo %~1 | find /i "\WindowsApps\" >nul && exit /b 0
"%~1" -c "import sys, venv; sys.exit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>&1
if not errorlevel 1 set "PY=%~1"
exit /b 0

rem ===========================================================================
:hata_python
echo.
echo  HATA: Python kurulamadı. https://www.python.org/downloads/ adresinden
echo  Python 3'ü kurup ("Add python.exe to PATH" işaretli) kurulumu tekrar çalıştırın.
goto hata_son
:hata_indirme
echo.
echo  HATA: İndirme başarısız. İnternet bağlantınızı kontrol edip tekrar deneyin.
goto hata_son
:hata_acma
echo.
echo  HATA: İndirilen program arşivi açılamadı.
goto hata_son
:hata_kopyalama
echo.
echo  HATA: Dosyalar %HEDEF% klasörüne kopyalanamadı. Klasöre yazma izniniz
echo  olduğundan ve programın açık olmadığından emin olun.
goto hata_son
:hata_venv
echo.
echo  HATA: Python ortamı (.venv) oluşturulamadı.
goto hata_son
:hata_pip
echo.
echo  HATA: openpyxl kurulamadı. İnternet bağlantınızı kontrol edip tekrar deneyin.
goto hata_son
:hata_son
if exist "%GECICI%" rmdir /s /q "%GECICI%"
echo.
pause
exit /b 1
