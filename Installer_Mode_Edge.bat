@echo off
setlocal
cd /d "%~dp0"
set "JIRA_PY=python"
python -c "import sys; sys.exit(sys.version_info < (3,10))" >nul 2>&1
if not errorlevel 1 goto deps
set "JIRA_PY=py -3"
py -3 -c "import sys; sys.exit(sys.version_info < (3,10))" >nul 2>&1
if errorlevel 1 goto fail
:deps
echo Verification du module de telechargement dans Microsoft Edge...
%JIRA_PY% -c "from playwright.async_api import async_playwright" >nul 2>&1
if not errorlevel 1 goto run
%JIRA_PY% -m pip install --user "playwright>=1.51,<2"
if errorlevel 1 goto fail
:run
echo Le mode Edge est pret. Microsoft Edge doit deja etre installe.
call Ouvrir_Jira_Outlook.bat
exit /b %errorlevel%
:fail
echo Le module n'a pas pu etre installe. Les regles de ton poste peuvent bloquer l'installation.
pause
exit /b 1
