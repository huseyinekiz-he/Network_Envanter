@echo off
setlocal
cd /d "%~dp0"
title Network Envanter - EXE derleme
echo ================================================
echo  Network Envanter - tek EXE derleme
echo ================================================
echo.
REM Kurumsal SSL denetimi nedeniyle pip "CERTIFICATE_VERIFY_FAILED" veriyorsa alttaki satirin
REM basindaki REM'i kaldirin (yalnizca bu 3 adres icin sertifika kontrolunu atlar):
REM set PIP_TRUSTED_HOST=pypi.org files.pythonhosted.org pypi.python.org

set EXE_MODU=onefile
if /i "%~1"=="onedir" set EXE_MODU=onedir

where python >nul 2>nul
if errorlevel 1 (
  echo [HATA] Python bulunamadi. Python 3.11 64-bit kurun ve "Add Python to PATH" secenegini isaretleyin.
  goto :hata
)
python --version
echo Mod: %EXE_MODU%
echo.

echo [1/5] Gerekli paketler kuruluyor ...
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :hata

echo.
echo [2/5] Paramiko surumu kontrol ediliyor - 5.x eski Cisco cihazlari icin uygun degil ...
python -c "import sys, paramiko; v=paramiko.__version__; print('paramiko', v); sys.exit(0 if int(v.split('.')[0])<5 else 1)"
if errorlevel 1 (
  echo [HATA] Paramiko 5.x kurulu. Su komutu calistirip tekrar deneyin: python -m pip install "paramiko<5"
  goto :hata
)

echo.
echo [3/5] EXE derleniyor - birkac dakika surebilir ...
python -m PyInstaller --noconfirm --clean network_envanter.spec
if errorlevel 1 goto :hata

if "%EXE_MODU%"=="onedir" (set HEDEF=dist\network_envanter) else (set HEDEF=dist)

echo.
echo [4/5] Ornek dosyalar kopyalaniyor ...
copy /y networks.txt "%HEDEF%\" >nul
copy /y credentials.txt "%HEDEF%\" >nul

echo.
echo [5/5] Kendi kendine kontrol calistiriliyor ...
"%HEDEF%\network_envanter.exe" --kontrol
if errorlevel 1 goto :hata

echo.
echo ================================================
echo [TAMAM] Derleme bitti.
echo   EXE : %HEDEF%\network_envanter.exe
certutil -hashfile "%HEDEF%\network_envanter.exe" SHA256
echo.
echo Kapali aga tasinacak dosyalar ^(%HEDEF% klasoru^):
echo   network_envanter.exe + networks.txt + credentials.txt
echo   ^(SHA256 degerini guvenlik birimine bildirebilirsiniz^)
echo ================================================
pause
exit /b 0

:hata
echo.
echo [HATA] Derleme basarisiz oldu. Yukaridaki mesajlari kontrol edin.
pause
exit /b 1
