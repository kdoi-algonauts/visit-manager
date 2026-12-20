@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
set "VISIT_DEST=%~dp0"
echo 面会管理のセットアップを開始します。Excelの面会管理を閉じてください。
echo GitHub から最新版を取得しています...
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy RemoteSigned -Command ^
 "$ErrorActionPreference='Stop'; $tmp=Join-Path $env:TEMP ([guid]::NewGuid().ToString()); try {" ^
 " [void][IO.Directory]::CreateDirectory($tmp); $zip=Join-Path $tmp 'main.zip';" ^
 " [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12;" ^
 " Invoke-WebRequest -UseBasicParsing -Uri 'https://codeload.github.com/kdoi-algonauts/visit-manager/zip/refs/heads/main' -OutFile $zip -TimeoutSec 120;" ^
 " Expand-Archive -LiteralPath $zip -DestinationPath $tmp;" ^
 " & (Join-Path $tmp 'visit-manager-main/src/install-windows.ps1') -Destination $env:VISIT_DEST" ^
 "} catch { Write-Host $_.Exception.Message -ForegroundColor Red; exit 1 } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }"
if errorlevel 1 goto failed
echo 完了しました。「面会管理を起動.cmd」をダブルクリックしてください。
pause
exit /b 0
:failed
echo セットアップできませんでした。上のメッセージを管理者にお伝えください。
pause
exit /b 1
