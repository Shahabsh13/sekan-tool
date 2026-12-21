@echo off
title Sekan Tax Probe
echo In Sekan open the sales invoice and the temp-file list, then press Enter (takes up to 2 minutes).
pause
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0probe.ps1"
echo.
echo A file "SekanTaxProbe.txt" is on your Desktop. Send it to Hark.
pause
