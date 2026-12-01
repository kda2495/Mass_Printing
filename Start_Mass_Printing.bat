@echo off
set "PSHELL=powershell.exe"
where pwsh.exe >nul 2>&1 && set "PSHELL=pwsh.exe"
echo "%~dp0Mass_Printing.ps1"
%PSHELL% -NoProfile -ExecutionPolicy Bypass -File "%~dp0Mass_Printing.ps1"
pause
