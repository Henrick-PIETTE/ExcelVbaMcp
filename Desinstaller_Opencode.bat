@echo off
rem Double-cliquez pour desinstaller le serveur MCP Excel (mcp-excel) d'opencode.
title Desinstallation de mcp-excel d'opencode
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0installation.ps1" -Client Opencode -Desinstaller
echo.
pause
