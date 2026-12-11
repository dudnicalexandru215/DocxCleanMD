@echo off
chcp 65001 >nul
title Build DocxClean MD
cd /d "%~dp0"

echo ============================================
echo   DocxClean MD - Build .exe (PyInstaller)
echo ============================================
echo.

REM --- 1) Verificare Python ---
python --version >nul 2>&1
if errorlevel 1 (
    echo [EROARE] Python nu este instalat sau nu e in PATH.
    echo Instaleaza de la https://www.python.org/downloads/
    echo si bifeaza "Add Python to PATH" la instalare.
    pause
    exit /b 1
)

REM --- 2) Instalare dependente ---
echo [1/4] Instalez dependentele...
pip install -q -r requirements.txt pyinstaller
if errorlevel 1 (
    echo [EROARE] Instalarea dependentelor a esuat. Verifica conexiunea la internet.
    pause
    exit /b 1
)

REM --- 3) Generare icon.ico din assets\icon.png (daca exista) ---
echo [2/4] Generez iconurile...
python tools\make_icon.py
if errorlevel 1 (
    echo [EROARE] Generarea iconurile a esuat.
    pause
    exit /b 1
)

REM --- 4) Build ---
echo [3/4] Generez executabilul...

if exist assets\icon.ico (
    set ICON_ARGS=--icon assets\icon.ico --add-data "assets\icon.ico;."
) else (
    set ICON_ARGS=
)

pyinstaller --noconfirm --onefile --windowed --name DocxCleanMD ^
    %ICON_ARGS% ^
    --collect-all customtkinter ^
    --collect-all tkinterdnd2 ^
    main.py
if errorlevel 1 (
    echo [EROARE] Build-ul a esuat. Vezi mesajele de mai sus.
    pause
    exit /b 1
)

echo.
echo [4/4] GATA!
echo Executabilul se afla aici:  %cd%\dist\DocxCleanMD.exe
echo.
if exist assets\icon.ico (
    echo Iconul custom a fost aplicat pe .exe si pe fereastra aplicatiei.
) else (
    echo [INFO] Nu exista assets\icon.png - exe-ul foloseste iconul implicit.
    echo        Salveaza imaginea dorita ca assets\icon.png si ruleaza din nou.
)
echo.
echo Acel .exe functioneaza pe ORICE calculator Windows 10/11 x64,
echo FARA sa aiba Python instalat. Doar copiaza-l si ruleaza-l.
echo.
pause
