@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
rem Usage: setup.cmd             choose a version from the list
rem        setup.cmd v0.24.0     install that version without asking
rem        setup.cmd main        development version (trial only)
set "VISIT_DEST=%~dp0"
set "VISIT_SETUP=%~f0"
set "VISIT_VERSION=%~1"
echo 面会管理のセットアップを開始します。Excelの面会管理を閉じてください。
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy RemoteSigned -Command ^
 "$s=[IO.File]::ReadAllText($env:VISIT_SETUP,[Text.Encoding]::UTF8); Invoke-Expression $s.Substring($s.IndexOf('#'+'#POWERSHELL'))"
if errorlevel 1 goto failed
echo 完了しました。「面会管理.xlsm」を開いてください。
pause
exit /b 0
:failed
echo セットアップできませんでした。上のメッセージを管理者にお伝えください。
pause
exit /b 1

##POWERSHELL: everything below runs in PowerShell (cmd never reaches it).
$ErrorActionPreference = 'Stop'
$repo = 'kdoi-algonauts/visit-manager'
$dest = $env:VISIT_DEST
$requested = "$env:VISIT_VERSION".Trim()
$marker = Join-Path $dest '.visit-manager-version'
$tmp = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
function Confirm-Step([string]$message) {
    return ((Read-Host "$message [y/N]") -match '^[yY]')
}
function VersionOf([string]$label) {
    if ($label -match '^v(\d+\.\d+\.\d+)$') { return [version]$Matches[1] }
    return $null
}
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $current = ''
    if (Test-Path -LiteralPath $marker) { $current = (Get-Content -LiteralPath $marker -Raw -Encoding UTF8).Trim() }
    if ($current) { Write-Host "現在のバージョン: $current" }

    # Released versions are the tags vX.Y.Z on GitHub, newest first.
    $releases = @()
    try {
        $releases = @(Invoke-RestMethod -UseBasicParsing -Uri "https://api.github.com/repos/$repo/tags?per_page=100" -TimeoutSec 60 |
            ForEach-Object { $_ } | Where-Object { $_.name -match '^v\d+\.\d+\.\d+$' } |
            Sort-Object { VersionOf $_.name } -Descending)
    } catch {
        Write-Host "バージョン一覧を取得できませんでした（$($_.Exception.Message)）。" -ForegroundColor Yellow
    }

    $choice = $requested
    if (-not $choice) {
        if ($releases.Count -gt 0) {
            Write-Host ''
            Write-Host '取得するバージョンを選んでください。'
            $shown = @($releases | Select-Object -First 9)
            for ($i = 0; $i -lt $shown.Count; $i++) {
                $notes = @()
                if ($i -eq 0) { $notes += '最新' }
                if ($shown[$i].name -eq $current) { $notes += '現在' }
                $suffix = if ($notes.Count) { '（' + ($notes -join '・') + '）' } else { '' }
                Write-Host ("  [{0}] {1}{2}" -f ($i + 1), $shown[$i].name, $suffix)
            }
            Write-Host '  一覧にない版は v0.23.1 のように入力。開発中の版は main（試用専用）。'
            $answer = (Read-Host "番号またはバージョン（Enterで $($shown[0].name)）").Trim()
            if (-not $answer) { $choice = $shown[0].name }
            elseif ($answer -match '^\d$' -and [int]$answer -ge 1 -and [int]$answer -le $shown.Count) { $choice = $shown[[int]$answer - 1].name }
            else { $choice = $answer }
        } else {
            $choice = (Read-Host '取得するバージョンを入力してください（例 v0.24.0。開発中の版は main）').Trim()
            if (-not $choice) { throw 'バージョンが入力されなかったため中止しました。' }
        }
    }
    if ($choice -match '^\d+\.\d+\.\d+$') { $choice = 'v' + $choice }
    if ($choice -cne 'main' -and $choice -notmatch '^v\d+\.\d+\.\d+$') { throw "バージョンは v0.24.0 のように指定してください: $choice" }
    if ($choice -ne 'main' -and $releases.Count -gt 0 -and -not ($releases | Where-Object { $_.name -eq $choice })) {
        throw "$choice は GitHub にありません。"
    }

    if ($choice -eq 'main') {
        Write-Host '開発中の版（main）は確認前の変更を含みます。本番のDBでは使わないでください。' -ForegroundColor Yellow
        if (-not (Confirm-Step 'main を取得しますか？')) { throw '中止しました。' }
    } else {
        $from = VersionOf $current
        $to = VersionOf $choice
        if ($from -and $to -and $to -lt $from) {
            Write-Host "現在の $current より古い $choice に戻します。新しい版で追加した設定を古い版は読めないことがあります（例: 制約設定の affiliations は v0.24.0 から）。" -ForegroundColor Yellow
            if (-not (Confirm-Step '古いバージョンに戻しますか？')) { throw '中止しました。' }
        }
    }

    $ref = if ($choice -eq 'main') { 'refs/heads/main' } else { "refs/tags/$choice" }
    Write-Host "GitHub から $choice を取得しています..."
    [void][IO.Directory]::CreateDirectory($tmp)
    $zip = Join-Path $tmp 'visit-manager.zip'
    Invoke-WebRequest -UseBasicParsing -Uri "https://codeload.github.com/$repo/zip/$ref" -OutFile $zip -TimeoutSec 120
    Expand-Archive -LiteralPath $zip -DestinationPath $tmp
    $root = @(Get-ChildItem -LiteralPath $tmp -Directory)
    if ($root.Count -ne 1) { throw '取得したファイルの形式が想定と違います。' }
    $root = $root[0].FullName
    $version = (Get-Content -LiteralPath (Join-Path $root 'VERSION') -Raw).Trim()
    if ($choice -ne 'main' -and "v$version" -ne $choice) { throw "取得した内容のバージョン（$version）が $choice と一致しません。中止しました。" }

    & (Join-Path $root 'src/install-windows.ps1') -Destination $dest
    $label = if ($choice -eq 'main') { "main ($version)" } else { $choice }
    [IO.File]::WriteAllText($marker, $label, (New-Object Text.UTF8Encoding($false)))
    Write-Host "面会管理 $label を用意しました。"
} catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
exit 0
