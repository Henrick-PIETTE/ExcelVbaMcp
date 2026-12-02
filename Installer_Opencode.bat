@echo off
rem Double-cliquez pour installer le serveur MCP Excel (mcp-excel) dans opencode.
title Installation de mcp-excel dans opencode
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0installation.ps1" -Client Opencode
echo.
pause
