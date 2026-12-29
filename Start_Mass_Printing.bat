@echo off
setlocal
set "SCRIPT=%~dp0Mass_Printing.ps1"
set "PSHELL=powershell.exe"
where pwsh.exe >nul 2>&1 && set "PSHELL=pwsh.exe"
echo "%SCRIPT%"
%PSHELL% -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%"
pause
