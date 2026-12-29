@echo off
setlocal
set "SCRIPT=%~dp0Mass_Printing.ps1"
set "PSHELL=powershell.exe"
echo "%SCRIPT%"
where /q pwsh.exe && set "PSHELL=pwsh.exe"
%PSHELL% -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%"
pause >nul
