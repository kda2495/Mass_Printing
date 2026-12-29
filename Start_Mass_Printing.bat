@echo off
setlocal
set "SCRIPT=%~dp0Mass_Printing.ps1"
set "PSHELL=powershell.exe"
where /q pwsh.exe && set "PSHELL=pwsh.exe"
echo "%SCRIPT%"
%PSHELL% -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%"
pause
