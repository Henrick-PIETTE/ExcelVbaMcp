@echo off
rem Double-cliquez pour desinstaller le serveur MCP Excel (mcp-excel) de Claude Code.
title Desinstallation de mcp-excel de Claude Code
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0installation.ps1" -Client ClaudeCode -Desinstaller
echo.
pause
