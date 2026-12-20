param(
    [Parameter(Mandatory=$true)][string]$Destination,
    # setup.cmd asks this in the console; without it the first run shows a dialog.
    [string]$Start=''
)
$ErrorActionPreference = 'Stop'
$phase = '更新準備'
trap {
    $line = $_.InvocationInfo.ScriptLineNumber
    $message = $_.Exception.Message
    if ($message.StartsWith('Excel作成失敗')) { throw $message }
    throw "セットアップ失敗（${phase}、install-windows.ps1 $line 行） $message"
}
if ('', 'sample', 'empty' -cnotcontains $Start) { throw "Start は sample か empty です: $Start" }
$root = Split-Path -Parent $PSScriptRoot
$version = (Get-Content -LiteralPath (Join-Path $root 'VERSION') -Raw).Trim()
$book = '面会管理.xlsm'
$target = Join-Path $Destination $book
$db = Join-Path $Destination 'db'
$sample = Join-Path $root 'sample_data'
if (Test-Path -LiteralPath (Join-Path $Destination '利用状況.txt')) {
    throw '使用中です。利用状況.txt を確認し、終了後に更新してください。'
}
$update = [IO.File]::Exists($target)
$initialize = -not (Test-Path -LiteralPath $db)
if ($update) {
    try {
        $handle = [IO.File]::Open($target,'Open','ReadWrite','None')
        $handle.Dispose()
    } catch { throw '面会管理.xlsm を全員が閉じてから再実行してください。書き込み権限もご確認ください。' }
}
if ($initialize) {
    $message = "db フォルダーがありません。サンプルデータで試しますか？`r`n`r`nはい：架空の入居者・予約を含むサンプルを db にコピーします。`r`nいいえ：入居者・予約が空の db を作ります。sample_data を参考に入居者と設定を登録してください。`r`nキャンセル：セットアップを中止します。"
    if ($Start -eq 'sample') { $choice = 6 } elseif ($Start -eq 'empty') { $choice = 7 } else {
    $choice = (New-Object -ComObject WScript.Shell).Popup($message,0,'面会管理の初回設定', 3 + 32 + 256)
    }
    if ($choice -notin 6,7) { throw '初回設定を中止しました。' }
} else {
    $phase = '既存DB検査'
    Write-Host '既存DBを検査しています。'
    $schema = Get-Content -LiteralPath (Join-Path $root 'schema/schema.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($entry in $schema.PSObject.Properties) {
        $name = $entry.Name + '.csv'
        $path = Join-Path $db $name
        if (![IO.File]::Exists($path) -or (Get-Content -LiteralPath $path -Encoding UTF8 -TotalCount 1) -cne ($entry.Value -join ',')) {
            throw "db の $name がないか、列順が異なります。更新を中止しました。"
        }
    }
    foreach ($reservation in (Import-Csv -LiteralPath (Join-Path $db 'visit_reservations.csv') -Encoding UTF8)) {
        if ($reservation.id -cnotmatch '^\d{12}[a-z]{2}[A-Z]$' -or ($reservation.changed_from_id -and $reservation.changed_from_id -cnotmatch '^\d{12}[a-z]{2}[A-Z]$')) {
            throw "旧形式の予約IDが含まれています。現行DBは変更せず更新を中止しました。管理者にご確認ください。"
        }
    }
    $keys = @(Import-Csv -LiteralPath (Join-Path $db 'visit_policy.csv') -Encoding UTF8 | ForEach-Object { $_.key })
    # Keep in sync with OPTIONAL_POLICY_KEYS and the VBA policy defaults.
    $optional = @('affiliations','affiliation_codes','end_of_life_ignore_capacity','max_choice_buttons','max_time_slot_buttons')
    foreach ($item in (Import-Csv -LiteralPath (Join-Path $sample 'visit_policy.csv') -Encoding UTF8 | Where-Object { $_.key -cnotin $optional })) {
        if ($keys -cnotcontains $item.key) { throw "visit_policy.csv に $($item.key) がありません。管理者にご確認ください。" }
    }
}
$phase = 'Excel作成'
Write-Host "面会管理 v$version を作成しています。しばらくお待ちください。"
& (Join-Path $PSScriptRoot 'build-windows.ps1')
$phase = '作成したExcelファイルの検査'
Write-Host '作成したExcelファイルを確認しています。'
$built = Join-Path $root $book
Add-Type -AssemblyName System.IO.Compression.FileSystem
$archive = [IO.Compression.ZipFile]::OpenRead($built)
try {
    foreach ($part in 'xl/workbook.xml','xl/vbaProject.bin') {
        $entry = $archive.GetEntry($part)
        if ($null -eq $entry -or $entry.Length -le 0) { throw 'Excelファイルの作成に失敗しました。' }
    }
} finally { $archive.Dispose() }

$phase = '起動ファイルの配置'
# Stage on the destination volume. Never merge files into an existing db.
$stage = Join-Path $Destination ('.visit-' + [guid]::NewGuid())
[void][IO.Directory]::CreateDirectory($stage)
try {
    $next = Join-Path $stage $book
    [IO.File]::Copy($built,$next)
    # A session may have started while Excel was generating the workbook.
    if (Test-Path -LiteralPath (Join-Path $Destination '利用状況.txt')) {
        throw '作成中に面会管理が開かれました。更新を中止しました。'
    }
    [void][IO.Directory]::CreateDirectory((Join-Path $Destination 'src'))
    foreach ($file in 'src/launch-windows.ps1','start.cmd') {
        $copy = Join-Path $stage ([IO.Path]::GetFileName($file))
        $installed = Join-Path $Destination $file
        [IO.File]::Copy((Join-Path $root $file),$copy)
        if ($file -eq 'start.cmd' -and ![IO.File]::Exists($installed)) {
            $oldName = Join-Path $Destination '面会管理を起動.cmd'
            if ([IO.File]::Exists($oldName) -and
                [IO.File]::ReadAllText($oldName) -ceq [IO.File]::ReadAllText($copy)) {
                [IO.File]::Move($oldName,$installed)
                continue
            }
        }
        if ([IO.File]::Exists($installed)) {
            [IO.File]::Replace($copy,$installed,(Join-Path $stage ([IO.Path]::GetRandomFileName())))
        } else {
            [IO.File]::Move($copy,$installed)
        }
    }
    if ($initialize) {
        $phase = '初期DB作成'
        $fresh = Join-Path $stage 'db'
        [void][IO.Directory]::CreateDirectory($fresh)
        if ($choice -eq 6) {
            # The sample dates are written around $sampleAnchor. Move them forward by whole weeks
            # (weekday rules stay valid) so a trial today still shows upcoming and recent visits.
            # Keep in step with SAMPLE_ANCHOR in src/sample_db.py.
            $sampleAnchor = [datetime]'2026-12-19'
            $shift = [Math]::Max(0, [Math]::Floor(((Get-Date).Date - $sampleAnchor).TotalDays / 7) * 7)
            $dateColumn = @{ 'visit_reservations.csv' = 3; 'visit_schedule.csv' = 1 }
            foreach ($csv in (Get-ChildItem -LiteralPath $sample -Filter '*.csv' -File)) {
                $csvTarget = Join-Path $fresh $csv.Name
                if ($shift -eq 0 -or -not $dateColumn.ContainsKey($csv.Name)) {
                    [IO.File]::Copy($csv.FullName,$csvTarget)
                    continue
                }
                $column = $dateColumn[$csv.Name]
                $lines = [IO.File]::ReadAllLines($csv.FullName,[Text.Encoding]::UTF8)
                for ($i = 1; $i -lt $lines.Length; $i++) {
                    $fields = $lines[$i].Split(',')
                    if ($fields[$column] -match '^\d{4}-\d{2}-\d{2}$') {
                        $fields[$column] = ([datetime]::ParseExact($fields[$column],'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)).AddDays($shift).ToString('yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)
                        if ($csv.Name -ceq 'visit_reservations.csv') {
                            foreach ($idColumn in 0,10) {
                                if ($fields[$idColumn]) {
                                    $idText = $fields[$idColumn]
                                    $newPrefix = ([datetime]::ParseExact($idText.Substring(0,8),'yyyyMMdd',[Globalization.CultureInfo]::InvariantCulture)).AddDays($shift).ToString('yyyyMMdd',[Globalization.CultureInfo]::InvariantCulture)
                                    $fields[$idColumn] = $newPrefix + $idText.Substring(8)
                                }
                            }
                        }
                        $lines[$i] = $fields -join ','
                    }
                }
                [IO.File]::WriteAllLines($csvTarget,$lines,(New-Object Text.UTF8Encoding($true)))
            }
            Write-Host 'サンプルの入居者・予約が入っています。本番の面会には使用しないでください。'
        } else {
            $examples = Join-Path $Destination 'sample_data'
            if (!(Test-Path -LiteralPath $examples)) {
                Copy-Item -LiteralPath $sample -Destination $examples -Recurse
            }
            foreach ($name in 'resident_master.csv','visit_reservations.csv') {
                $header = Get-Content -LiteralPath (Join-Path $sample $name) -Encoding UTF8 -TotalCount 1
                [IO.File]::WriteAllText((Join-Path $fresh $name),$header + "`r`n",[Text.Encoding]::UTF8)
            }
            [IO.File]::Copy((Join-Path $sample 'visit_policy.csv'),(Join-Path $fresh 'visit_policy.csv'))
            # Keep the CSV header unquoted, as required by the workbook.
            $schedule = Get-Content -LiteralPath (Join-Path $sample 'visit_schedule.csv') -Encoding UTF8
            $defaults = @($schedule[0]) + @($schedule | Where-Object { $_ -match '^[0-9]+,,,' })
            [IO.File]::WriteAllLines((Join-Path $fresh 'visit_schedule.csv'),[string[]]$defaults,[Text.Encoding]::UTF8)
            Write-Host 'sample_data を参考に、入居者管理・日時管理・制約設定で登録して「DB保存」を押してください。'
        }
        [IO.Directory]::Move($fresh,$db)
    }
    $phase = 'Excelファイルの配置'
    if ($update) {
        $backup = Join-Path $Destination ('面会管理_更新前_' + (Get-Date -Format 'yyyyMMdd_HHmmss_fff') + '.xlsm')
        [IO.File]::Replace($next,$target,$backup)
        Write-Host "更新前のファイルを残しました。 $backup"
    } else {
        [IO.File]::Move($next,$target)
    }
} finally {
    Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
}
