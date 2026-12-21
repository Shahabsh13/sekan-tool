@echo off
title Sekan import - TEST
echo In Sekan open "Sales invoice" (faktor frosh). This TEST loads ONE file and sets its date; it does NOT press F9.
pause
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0SekanImport.ps1" -Test
pause
