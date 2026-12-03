@echo off
setlocal EnableExtensions
set "JIRA_OUTLOOK_BROWSER=firefox"
call "%~dp0Ouvrir_Jira_Outlook.bat"
exit /b %errorlevel%
