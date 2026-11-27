@echo off
title NitroType FR - Compilation EXE
echo ============================================
echo   NitroType FR - Compilation en .exe
echo ============================================
echo.

call venv\Scripts\activate.bat

:: Nettoyer les anciens builds
if exist dist rmdir /s /q dist
if exist build rmdir /s /q build
if exist NitroTypeFR.spec del NitroTypeFR.spec

echo Compilation en cours (peut prendre 1-2 minutes)...
echo.

pyinstaller ^
    --onefile ^
    --windowed ^
    --name "NitroTypeFR" ^
    --add-data "phrases.xlsx;." ^
    main.py

if errorlevel 1 (
    echo.
    echo ERREUR lors de la compilation.
    pause
    exit /b 1
)

echo.
echo ============================================
echo   Succes ! Le fichier se trouve dans :
echo   dist\NitroTypeFR.exe
echo.
echo   Copiez aussi phrases.xlsx a cote du .exe
echo   pour pouvoir personnaliser les phrases.
echo ============================================
pause
