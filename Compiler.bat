@echo off
rem Double-cliquez pour compiler le serveur MCP Excel en programme autonome.
rem Resultat : le dossier Distribution (programme + fichiers d'installation), sans le code source.
title Compilation du serveur MCP Excel
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1"
echo.
pause
