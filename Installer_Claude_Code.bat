@echo off
rem Double-cliquez pour installer le serveur MCP Excel (mcp-excel) dans Claude Code.
title Installation de mcp-excel dans Claude Code
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0installation.ps1" -Client ClaudeCode
echo.
pause
