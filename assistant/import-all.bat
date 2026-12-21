@echo off
title Sekan import - ALL
echo In Sekan open "Sales invoice" (faktor frosh). Do not touch mouse/keyboard until it finishes.
pause
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0SekanImport.ps1"
pause
