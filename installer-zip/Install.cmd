@echo off
chcp 65001 >nul
title WorkTab v1.0.0 — Pemasang
echo ============================================================
echo   WorkTab v1.0.0
echo   Dibuat oleh: Firman
echo   Tab dokumen untuk Microsoft Word, Excel, dan PowerPoint
echo ============================================================
echo.

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"

"%PS%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install-zip.ps1" -SourceRoot "%~dp0."
echo.
pause
