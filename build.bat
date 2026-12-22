@echo off
title Compilation Timbres Fiscaux

echo.
echo ============================================================
echo   Compilation du Registre des Timbres Fiscaux
echo   Produit : dist\timbres-fiscaux.exe
echo ============================================================
echo.

:: 1. Recherche de Python 3.10 ou plus : PATH, lanceur py, puis dossiers habituels
set "PY="
set "PYTEST=import sys; sys.exit(sys.version_info < (3, 10))"
python -c "%PYTEST%" >nul 2>&1
if not errorlevel 1 set "PY=python"
if not defined PY (
    py -3 -c "%PYTEST%" >nul 2>&1
    if not errorlevel 1 set "PY=py -3"
)
if not defined PY for %%B in ("%LOCALAPPDATA%\Programs\Python" "%LOCALAPPDATA%\Python" "%ProgramFiles%" "%SystemDrive%\.") do if exist "%%~B\" (
    pushd "%%~B"
    for /d %%D in (Python3* pythoncore-3*) do (
        "%%~B\%%D\python.exe" -c "%PYTEST%" >nul 2>&1
        if not errorlevel 1 set PY="%%~B\%%D\python.exe"
    )
    popd
)

if not defined PY (
    echo   ERREUR : aucun Python 3.10 ou plus n'a ete trouve sur ce poste.
    echo.
    echo   Installez Python depuis :
    echo   https://www.python.org/downloads/
    echo   puis relancez ce script.
    echo.
    pause
    exit /b 1
)
echo   Python detecte : %PY%
%PY% --version
echo.

:: 2. Installation des dependances
echo   Installation des dependances...
echo   (flask, pypdf, openpyxl, pyinstaller)
%PY% -m pip --version >nul 2>&1
if errorlevel 1 (
    echo   pip absent : installation de pip...
    %PY% -m ensurepip --upgrade
)
%PY% -m pip install --upgrade flask pypdf openpyxl pyinstaller --quiet
if errorlevel 1 (
    echo.
    echo   ERREUR : L'installation des dependances a echoue.
    echo   Consultez le message ci-dessus pour le detail.
    echo   Causes possibles : connexion Internet, proxy, droits d'installation.
    echo.
    pause
    exit /b 1
)
echo   Dependances installees.
echo.

:: 3. Compilation PyInstaller
echo   Compilation en cours (1-2 minutes)...
%PY% -m PyInstaller --onefile --noconsole --name timbres-fiscaux app.py
if errorlevel 1 (
    echo.
    echo   ERREUR : La compilation PyInstaller a echoue.
    echo   Consultez les messages ci-dessus pour le detail.
    echo.
    pause
    exit /b 1
)

:: 4. Succes
echo.
echo ============================================================
echo   Compilation reussie !
echo ============================================================
echo.
echo   Fichier produit : dist\timbres-fiscaux.exe
echo.
echo   Etapes suivantes :
echo   ------------------------------------------------------------
echo   1. Copier dist\timbres-fiscaux.exe vers :
echo         \\SERVEUR\COMMUN\GESTION-TF\
echo.
echo   2. Sur chaque poste, creer un raccourci bureau vers :
echo         \\SERVEUR\COMMUN\GESTION-TF\timbres-fiscaux.exe
echo.
echo   3. Utilisation : double-clic sur le raccourci.
echo      Le navigateur s'ouvre automatiquement.
echo.
echo   4. Les donnees sont dans :
echo         \\SERVEUR\COMMUN\GESTION-TF\data\
echo   ------------------------------------------------------------
echo.
pause
