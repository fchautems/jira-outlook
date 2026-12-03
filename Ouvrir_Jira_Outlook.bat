@echo off
setlocal EnableExtensions
title Jira Outlook - demarrage
cd /d "%~dp0"
if errorlevel 1 goto fail

echo [1/4] Recherche de Python...
set "JIRA_PY=python"
python -c "import sys; sys.exit(sys.version_info < (3,10))" >nul 2>&1
if not errorlevel 1 goto deps
set "JIRA_PY=py -3"
py -3 -c "import sys; sys.exit(sys.version_info < (3,10))" >nul 2>&1
if not errorlevel 1 goto deps
echo Python 3.10 ou plus recent est introuvable.
goto fail

:deps
echo [2/4] Verification des modules Windows, Jira et Outlook...
%JIRA_PY% -c "import win32com.client, requests, truststore" >nul 2>&1
if not errorlevel 1 goto run
echo Installation des modules dans ton profil Windows...
%JIRA_PY% -m pip install --user pywin32 requests truststore
if errorlevel 1 goto fail
%JIRA_PY% -c "import win32com.client, requests, truststore" >nul 2>&1
if errorlevel 1 goto fail

:run
echo [3/4] Lecture des deux fichiers de configuration et ouverture de l'interface...
%JIRA_PY% -u "%~dp0jira_web.py"
if errorlevel 1 goto fail
exit /b 0

:fail
echo.
echo L'interface n'a pas demarre. Cette fenetre indique la derniere etape atteinte.
pause
exit /b 1
