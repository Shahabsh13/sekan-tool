@echo off
title Sekan Tax auto-send - TEST
echo Sekan Tax must be open. This TEST sends nothing.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0SekanTaxSend.ps1" -Test
echo.
echo Send the lines above (or %LOCALAPPDATA%\SekanBridge\taxsend.log) to Hark.
pause
