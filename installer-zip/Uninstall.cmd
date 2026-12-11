@echo off
chcp 65001 >nul
title WorkTab v1.0.0 — Hapus Instalasi
echo ============================================================
echo   WorkTab v1.0.0 — Hapus Instalasi
echo   Dibuat oleh: Firman
echo ============================================================
echo.

set "PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"

"%PS%" -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\uninstall-zip.ps1"
echo.
pause
