@echo off
chcp 65001 >nul
title Build DocxClean MD
cd /d "%~dp0"

echo ============================================
echo   DocxClean MD - build exe + instalator
echo ============================================
echo.

REM --- 1) Python ---
python --version >nul 2>&1
if errorlevel 1 (
    echo [EROARE] Python nu este instalat sau nu e in PATH.
    echo Instaleaza de la https://www.python.org/downloads/
    echo si bifeaza "Add Python to PATH" la instalare.
    pause
    exit /b 1
)

REM --- 2) Dependente ---
echo [1/4] Instalez dependentele...
python -m pip install -q -r requirements-dev.txt
if errorlevel 1 (
    echo [EROARE] Instalarea dependentelor a esuat. Verifica conexiunea la internet.
    pause
    exit /b 1
)

REM --- 3) Iconuri din assets\icon.png ---
echo [2/4] Generez iconurile...
python tools\make_icon.py
if errorlevel 1 (
    echo [EROARE] Generarea iconurilor a esuat.
    pause
    exit /b 1
)

REM --- 4) Exe (setarile sunt in DocxCleanMD.spec) ---
echo [3/4] Generez executabilul...
python -m PyInstaller --noconfirm DocxCleanMD.spec
if errorlevel 1 (
    echo [EROARE] Build-ul a esuat. Vezi mesajele de mai sus.
    pause
    exit /b 1
)

REM --- 5) Instalator, daca Inno Setup e instalat ---
echo [4/4] Compilez instalatorul...
for /f "delims=" %%v in ('python -c "from docxclean.config import __version__; print(__version__)"') do set APP_VER=%%v
set ISCC=
for %%p in ("%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" "%ProgramFiles%\Inno Setup 6\ISCC.exe" "%ProgramFiles(x86)%\Inno Setup 7\ISCC.exe" "%ProgramFiles%\Inno Setup 7\ISCC.exe" "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe") do (
    if exist %%p set ISCC=%%p
)
if not defined ISCC (
    echo [INFO] Inno Setup nu a fost gasit: instalatorul nu s-a compilat.
    echo        Instaleaza-l de la https://jrsoftware.org/isdl.php si ruleaza din nou.
    echo        Exe-ul e gata oricum: %cd%\dist\DocxCleanMD.exe
    pause
    exit /b 0
)
%ISCC% /Qp /DAppVer=%APP_VER% installer\installer.iss
if errorlevel 1 (
    echo [EROARE] Compilarea instalatorului a esuat.
    pause
    exit /b 1
)

echo.
echo GATA, versiunea %APP_VER%
echo   exe:         %cd%\dist\DocxCleanMD.exe
echo   instalator:  %cd%\Output\Setup_DocxCleanMD_%APP_VER%.exe
echo.
pause
