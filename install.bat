@echo off
title Dofus Pricer - Installation
color 0A
echo.
echo  =====================================================
echo    Dofus Pricer - Installation des dependances
echo  =====================================================
echo.

:: Vérifie que Python est installé
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERREUR] Python n'est pas installe ou pas dans le PATH.
    echo  Telecharge Python sur https://python.org
    echo  (coche "Add Python to PATH" pendant l'installation)
    pause
    exit /b 1
)

echo  [OK] Python detecte.
echo.
echo  Installation des librairies...
echo.

pip install pillow pynput google-generativeai openpyxl --quiet --break-system-packages 2>nul || pip install pillow pynput google-generativeai openpyxl --quiet

echo.
echo  =====================================================
echo    Installation terminee !
echo  =====================================================
echo.
echo  Lance maintenant : run.bat
echo.
pause
