@echo off
:: Wrapper so run-windows.ps1 can be double-clicked or called from cmd.
:: All arguments are forwarded to the PowerShell script.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0run-windows.ps1" %*
if %ERRORLEVEL% neq 0 pause
