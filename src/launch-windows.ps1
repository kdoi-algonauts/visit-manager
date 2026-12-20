# Shared Windows entry point. The exclusive CreateNew operation covers both formats.
$ErrorActionPreference = 'Stop'
$folder = Split-Path -Parent $PSScriptRoot
$status = Join-Path $folder '利用状況.txt'
$excel = Join-Path $folder '面会管理.xlsm'
$calc = Join-Path $folder '面会管理.ods'
$excelLock = Join-Path $folder '~$面会管理.xlsm'
$calcLock = Join-Path $folder '.~lock.面会管理.ods#'

function Show-Notice([string]$message, [int]$flags = 64) {
    return (New-Object -ComObject WScript.Shell).Popup($message,0,'面会管理', $flags)
}

function Show-Owner {
    # A concurrent launch may still be writing its first line.
    $info = ''
    for ($i=0; $i -lt 5 -and !$info; $i++) {
        try { $reader = [IO.File]::Open($status,'Open','Read','ReadWrite') }
        catch [IO.FileNotFoundException] {
            # The other PC finished between the check and this read.
            [void](Show-Notice "直前に使用が終わりました。もう一度「start.cmd」を開いてください。")
            return
        }
        try {
            $text = [IO.StreamReader]::new($reader,[Text.Encoding]::UTF8)
            try { $info = $text.ReadToEnd() } finally { $text.Dispose() }
        } finally { $reader.Dispose() }
        if (!$info) { Start-Sleep -Milliseconds 100 }
    }
    [void](Show-Notice "使用中のため起動できません。`r`n`r`n$info`r`n終了済みの場合は管理者にご連絡ください。" 48)
}

function Start-VisitWorkbook([string]$path) {
    if ($path -eq $excel) {
        Start-Process -FilePath $path
        return
    }
    # A Windows association for .ods can point to Excel, which cannot run Calc macros.
    $office = Get-Command soffice.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    $program = $office.Source
    foreach ($base in $env:ProgramW6432,$env:ProgramFiles,${env:ProgramFiles(x86)}) {
        if ($program) { break }
        if (!$base) { continue }
        $candidate = Join-Path $base 'LibreOffice/program/soffice.exe'
        if ([IO.File]::Exists($candidate)) { $program = $candidate }
    }
    if (!$program) { throw 'LibreOffice が見つかりません。管理者にご確認ください。' }
    Start-Process -FilePath $program -ArgumentList ('--calc "' + $path + '"')
}

function Test-OfficeLock([string]$path) {
    # Do not interpret network/permission errors as a closed workbook.
    try { [void][IO.File]::GetAttributes($path); return $true }
    catch [IO.FileNotFoundException] {
        [void][IO.File]::GetAttributes($status)
        return $false
    }
}

function Start-Visit {
    if (Test-Path -LiteralPath $status) { Show-Owner; return }
    $hasExcel = [IO.File]::Exists($excel)
    $hasCalc = [IO.File]::Exists($calc)
    if (!$hasExcel -and !$hasCalc) { throw '同じフォルダーに面会管理.xlsm または 面会管理.ods が必要です。' }
    if ($hasExcel -and $hasCalc) {
        $answer = Show-Notice "どちらを開きますか？`r`n`r`nはい　　Excel`r`nいいえ　LibreOffice Calc" 35
        if ($answer -notin 6,7) { return }
        $hasExcel = $answer -eq 6
    }
    if ($hasExcel) { $path = $excel; $marker = $excelLock; $app = 'Excel' }
    else { $path = $calc; $marker = $calcLock; $app = 'LibreOffice Calc' }

    try { $session = [IO.File]::Open($status,'CreateNew','Write','Read') }
    catch [IO.IOException] {
        if (Test-Path -LiteralPath $status) { Show-Owner; return }
        throw
    }
    $release = $true
    try {
        $info = "PC名　$env:COMPUTERNAME`r`nユーザー　$env:USERNAME`r`n利用開始　$(Get-Date -Format 'yyyy/MM/dd HH:mm:ss')`r`nアプリ　$app`r`n"
        $bytes = [Text.Encoding]::UTF8.GetPreamble() + [Text.Encoding]::UTF8.GetBytes($info)
        $session.Write($bytes,0,$bytes.Length)
        $session.Flush()
        if ((Test-OfficeLock $excelLock) -or (Test-OfficeLock $calcLock)) {
            throw '使用中のファイルがあります。直接起動またはロックの残留が考えられます。管理者にご確認ください。'
        }
        Start-VisitWorkbook $path
        $release = $false
        # Office may reuse a running process. Track this document, not the process.
        $timedOut = $false
        try {
            $deadline = [datetime]::UtcNow.AddMinutes(2)
            while (!(Test-OfficeLock $marker)) {
                if ([datetime]::UtcNow -ge $deadline) { $timedOut = $true; break }
                Start-Sleep -Milliseconds 250
            }
            if (!$timedOut) {
                do {
                    while (Test-OfficeLock $marker) { Start-Sleep -Seconds 2 }
                    Start-Sleep -Seconds 1
                } while (Test-OfficeLock $marker)
                $release = $true
            }
        } catch {
            # A dropped network connection must not end in an English system message.
            throw "共有フォルダーを確認できなくなりました。利用状況.txt は残しています。ブックを閉じてから管理者にご連絡ください。`r`n`r`n$($_.Exception.Message)"
        }
        if ($timedOut) { throw '起動の確認ができません。利用状況.txt は残しています。管理者にご連絡ください。' }
    } finally {
        $session.Dispose()
        if ($release) { [IO.File]::Delete($status) }
    }
}

try { Start-Visit }
catch { [void](Show-Notice $_.Exception.Message 16); exit 1 }
