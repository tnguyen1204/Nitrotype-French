@echo off
title NitroType FR - Installation
echo ============================================
echo   NitroType FR - Installation
echo ============================================
echo.

:: Verifier que Python est installe
python --version >nul 2>&1
if errorlevel 1 (
    echo ERREUR : Python n'est pas installe ou pas dans le PATH.
    echo Telechargez Python 3.10+ sur https://www.python.org/downloads/
    pause
    exit /b 1
)

echo [1/3] Creation de l'environnement virtuel...
python -m venv venv
if errorlevel 1 (
    echo ERREUR lors de la creation du venv.
    pause
    exit /b 1
)

echo [2/3] Installation des dependances...
call venv\Scripts\activate.bat
pip install --upgrade pip -q
pip install -r requirements.txt
if errorlevel 1 (
    echo ERREUR lors de l'installation des dependances.
    pause
    exit /b 1
)

echo [3/3] Creation du fichier phrases.xlsx...
python create_phrases.py
if errorlevel 1 (
    echo AVERTISSEMENT : Impossible de creer phrases.xlsx (les phrases par defaut seront utilisees).
)

echo.
echo ============================================
echo   Installation terminee avec succes !
echo   Lancez run.bat pour demarrer le jeu.
echo ============================================
pause
