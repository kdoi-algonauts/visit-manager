@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
rem Usage: setup.cmd             asks a few numbered questions (latest version by default)
rem        setup.cmd v0.26.2     uses that version (still shows the final confirmation)
rem        setup.cmd v0.26       newest release in that series
rem        setup.cmd main        development version, for trial folders only
set "VISIT_DEST=%~dp0"
set "VISIT_SETUP=%~f0"
set "VISIT_VERSION=%~1"
echo 面会管理のセットアップを始めます。使っている人全員が面会管理（Excel）を閉じてから進めてください。
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy RemoteSigned -Command ^
 "$s=[IO.File]::ReadAllText($env:VISIT_SETUP,[Text.Encoding]::UTF8); Invoke-Expression $s.Substring($s.IndexOf('#'+'#POWERSHELL'))"
if errorlevel 2 goto cancelled
if errorlevel 1 goto failed
if exist "%~dp0start.cmd" (
    echo 完了しました。「start.cmd」をダブルクリックしてください。
) else (
    echo 完了しました。インストールした版の起動ファイルを開いてください。
)
pause
exit /b 0
:cancelled
echo セットアップを中止しました。何も変更していません。
pause
exit /b 1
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

# Small question helpers: a wrong answer asks again instead of stopping.
function Read-Answer([string]$prompt) {
    return (Read-Host $prompt).Trim().Normalize([Text.NormalizationForm]::FormKC)
}
function Ask-YesNo([string]$question, [bool]$defaultYes) {
    $hint = if ($defaultYes) { '[Y/n]' } else { '[y/N]' }
    while ($true) {
        $answer = Read-Answer "$question $hint"
        if (-not $answer) { return $defaultYes }
        if ($answer -match '^(y|yes|はい)$') { return $true }
        if ($answer -match '^(n|no|いいえ)$') { return $false }
        Write-Host '  y（はい）か n（いいえ）で答えてください。' -ForegroundColor Yellow
    }
}
function Ask-Choice([string]$question, [string[]]$options) {
    Write-Host ''
    Write-Host $question
    for ($i = 0; $i -lt $options.Count; $i++) { Write-Host ("  {0}) {1}" -f ($i + 1), $options[$i]) }
    while ($true) {
        $answer = Read-Answer '番号を入力してください'
        $n = 0
        if ([int]::TryParse($answer, [ref]$n) -and $n -ge 1 -and $n -le $options.Count) { return $n }
        Write-Host ("  1～{0} の番号を入力してください。" -f $options.Count) -ForegroundColor Yellow
    }
}
function Stop-Setup([string]$message) { throw [OperationCanceledException]::new($message) }
function VersionOf([string]$label) {
    if ($label -match '^v(\d+\.\d+\.\d+)$') { return [version]$Matches[1] }
    return $null
}

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $current = ''
    if (Test-Path -LiteralPath $marker) { $current = (Get-Content -LiteralPath $marker -Raw -Encoding UTF8).Trim() }
    # Someone has 面会管理 open through start.cmd: say so before asking anything.
    $status = Join-Path $dest '利用状況.txt'
    if (Test-Path -LiteralPath $status) {
        Write-Host ''
        Write-Host '面会管理が使用中のため、いまはセットアップできません。' -ForegroundColor Yellow
        Write-Host (Get-Content -LiteralPath $status -Raw -Encoding UTF8)
        Write-Host '使っている人が閉じてから、もう一度実行してください。閉じているのにこの表示が出る場合は、管理者にご連絡ください。'
        Stop-Setup ''
    }
    $firstTime = -not (Test-Path -LiteralPath (Join-Path $dest 'db'))
    Write-Host ''
    Write-Host "  場所    : $dest"
    Write-Host ("  いまの版: " + $(if ($current) { $current } elseif ($firstTime) { 'なし（はじめてのセットアップ）' } else { '不明' }))

    # Released versions are the tags vX.Y.Z on GitHub, newest first.
    $releases = @()
    $catalogAvailable = $false
    try {
        $releases = @(Invoke-RestMethod -UseBasicParsing -Uri "https://api.github.com/repos/$repo/tags?per_page=100" -TimeoutSec 60 |
            ForEach-Object { $_ } | Where-Object { $_.name -match '^v\d+\.\d+\.\d+$' } |
            Sort-Object { VersionOf $_.name } -Descending | ForEach-Object { $_.name })
        # An empty tag list is different from a network error. Never silently install main.
        $catalogAvailable = $true
    } catch {
        Write-Host "  GitHub から版の一覧を取得できませんでした（$($_.Exception.Message)）。" -ForegroundColor Yellow
    }

    # 1. Which version (the latest unless the person says otherwise).
    $choice = $requested
    if ($choice -match '^v?([0-9]+\.[0-9]+)$') {
        $series = 'v' + $Matches[1] + '.'
        $latest = $releases | Where-Object { $_.StartsWith($series) } | Select-Object -First 1
        if (!$latest) { throw "$choice 系の公開版を確認できません。v0.26.2 のように末尾まで指定してください。" }
        $choice = $latest
    }
    if ($choice -match '^\d+\.\d+\.\d+$') { $choice = 'v' + $choice }
    if (-not $choice) {
        Write-Host ''
        if ($catalogAvailable -and !$releases.Count) {
            Stop-Setup 'GitHub に公開版のタグがありません。管理者にリリースを依頼してください。'
        } elseif (!$catalogAvailable) {
            while (-not $choice) {
                $answer = Read-Answer '使う版を入力してください（例 v0.26.2。わからない場合は Enter で中止）'
                if (-not $answer) { Stop-Setup '版が決まらなかったため中止しました。' }
                if ($answer -match '^\d+\.\d+\.\d+$') { $answer = 'v' + $answer }
                if ($answer -match '^v\d+\.\d+\.\d+$') { $choice = $answer } else { Write-Host '  v0.26.2 のように入力してください。' -ForegroundColor Yellow }
            }
        } elseif (Ask-YesNo ("最新版 {0} にします。よろしいですか？" -f $releases[0]) $true) {
            $choice = $releases[0]
        } else {
            $listed = @($releases | Select-Object -First 8)
            $labels = @($listed | ForEach-Object {
                $notes = @()
                if ($_ -eq $releases[0]) { $notes += '最新' }
                if ($_ -eq $current) { $notes += 'いま使っている版' }
                if ($notes.Count) { "$_（" + ($notes -join '・') + '）' } else { $_ }
            })
            $n = Ask-Choice 'どの版にしますか？' $labels
            $choice = $listed[$n - 1]
        }
    }
    if ($choice -cne 'main' -and $choice -notmatch '^v\d+\.\d+\.\d+$') { throw "版は v0.26.2 のように指定してください: $choice" }
    # A requested exact tag may be outside the first page. The ZIP and VERSION are checked below.
    if ($choice -match '^V[0-9]' ) { $choice = $choice.ToLowerInvariant() }
    if ($choice -eq 'main') {
        Write-Host '開発中の版（main）は確認前の変更を含みます。お試し用のフォルダーだけで使ってください。' -ForegroundColor Yellow
        if (-not (Ask-YesNo 'main を使いますか？' $false)) { Stop-Setup '' }
    }
    $from = VersionOf $current
    $to = VersionOf $choice
    if ($from -and $to -and $to -lt $from) {
        Write-Host "いまの $current より古い版です。新しい版で追加した設定を古い版は読めないことがあります。" -ForegroundColor Yellow
        if (-not (Ask-YesNo '古い版に戻しますか？' $false)) { Stop-Setup '' }
    }

    # 2. Only the first time: start with sample data or empty data. No default, so nobody lands in the wrong one.
    $start = ''
    if ($firstTime) {
        $n = Ask-Choice 'はじめてのセットアップです。どちらで始めますか？' @(
            'お試し（架空の入居者・予約が入ります。本番には使いません）',
            '本番（入居者・予約は空です。あとで登録します）')
        $start = @('sample', 'empty')[$n - 1]
    }

    # 3. Last look before anything changes.
    Write-Host ''
    Write-Host 'この内容で作成します。'
    Write-Host "  版      : $choice"
    $data = if ($start -eq 'sample') { 'お試し（架空のデータ）' } elseif ($start -eq 'empty') { '本番（空のデータ）' } else { 'いまのデータ（db）をそのまま使います' }
    Write-Host "  データ  : $data"
    Write-Host "  場所    : $dest"
    if (-not (Ask-YesNo '始めますか？' $true)) { Stop-Setup '' }

    $ref = if ($choice -eq 'main') { 'refs/heads/main' } else { "refs/tags/$choice" }
    Write-Host ''
    Write-Host "GitHub から $choice を取得しています..."
    [void][IO.Directory]::CreateDirectory($tmp)
    $zip = Join-Path $tmp 'visit-manager.zip'
    try {
        Invoke-WebRequest -UseBasicParsing -Uri "https://codeload.github.com/$repo/zip/$ref" -OutFile $zip -TimeoutSec 120
    } catch {
        if ($_.Exception.Response.StatusCode -eq 404) { throw "GitHub に $choice の配布ファイルがありません。版を確認してください。" }
        throw
    }
    Expand-Archive -LiteralPath $zip -DestinationPath $tmp
    $root = @(Get-ChildItem -LiteralPath $tmp -Directory)
    if ($root.Count -ne 1) { throw '取得したファイルの形式が想定と違います。' }
    $root = $root[0].FullName
    $version = (Get-Content -LiteralPath (Join-Path $root 'VERSION') -Raw).Trim()
    if ($choice -ne 'main' -and "v$version" -ne $choice) { throw "取得した内容の版（$version）が $choice と一致しません。中止しました。" }

    & (Join-Path $root 'src/install-windows.ps1') -Destination $dest -Start $start
    $label = if ($choice -eq 'main') { "main ($version)" } else { $choice }
    [IO.File]::WriteAllText($marker, $label, (New-Object Text.UTF8Encoding($false)))
    Write-Host "面会管理 $label を用意しました。"
} catch [OperationCanceledException] {
    if ($_.Exception.Message) { Write-Host $_.Exception.Message }
    exit 2
} catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
exit 0
