@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
if not exist "%~dp0src\launch-windows.ps1" (
    echo 起動用ファイルがありません。管理者にご連絡ください。
    pause
    exit /b 1
)
rem Windows PowerShell treats \\192.168.x.x or \\server.example shares as the Internet zone,
rem so RemoteSigned refuses this unsigned script there. A group policy still takes precedence.
start "面会管理 利用状況" /min "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0src\launch-windows.ps1"
