@echo off
setlocal
title Dofus Pricer
cd /d "%~dp0"

REM ============================================================
REM   LANCEUR UNIQUE - install auto au 1er run puis demarre
REM ============================================================

REM --- 1) Verifier Python ---
python --version >nul 2>&1
if errorlevel 1 (
    color 0C
    echo.
    echo  =====================================================
    echo    [ERREUR] Python n'est pas installe
    echo  =====================================================
    echo.
    echo    Telecharge Python sur : https://python.org/downloads
    echo    IMPORTANT : coche "Add Python to PATH" pendant l'install.
    echo.
    pause
    exit /b 1
)

REM --- 2) Verifier les librairies (rapide, juste un import) ---
python -c "import PIL, pynput, google.generativeai, openpyxl" >nul 2>&1
if errorlevel 1 (
    color 0E
    echo.
    echo  =====================================================
    echo    Premier lancement - installation des librairies
    echo    (ca prend ~30 secondes, une seule fois)
    echo  =====================================================
    echo.
    pip install --quiet --disable-pip-version-check pillow pynput google-generativeai openpyxl --break-system-packages 2>nul
    if errorlevel 1 (
        pip install --quiet --disable-pip-version-check pillow pynput google-generativeai openpyxl
    )
    python -c "import PIL, pynput, google.generativeai, openpyxl" >nul 2>&1
    if errorlevel 1 (
        color 0C
        echo.
        echo  [ERREUR] L'installation a echoue.
        echo  Verifie ta connexion internet puis relance ce fichier.
        echo.
        pause
        exit /b 1
    )
    echo.
    echo  [OK] Installation reussie !
    echo.
)

REM --- 3) Creer un raccourci bureau au 1er lancement (silencieux) ---
if not exist "%~dp0.shortcut_created" (
    powershell -NoProfile -ExecutionPolicy Bypass -Command ^
        "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Dofus Pricer.lnk');" ^
        "$s.TargetPath='%~f0';" ^
        "$s.WorkingDirectory='%~dp0';" ^
        "$s.IconLocation='%SystemRoot%\System32\imageres.dll,109';" ^
        "$s.Save()" >nul 2>&1
    echo done > "%~dp0.shortcut_created"
)

REM --- 4) Lancer l'app SANS fenetre console (pythonw) ---
start "" pythonw "%~dp0dofus_pricer.py"
exit /b 0
