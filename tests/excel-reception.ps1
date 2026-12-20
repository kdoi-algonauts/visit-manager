# Developer-only integration test. Build a disposable workbook with isolated CSVs.
param([switch]$DbOnly)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$temp = Join-Path ([IO.Path]::GetTempPath()) ('visit-test-' + [guid]::NewGuid())
$excel = $null
$book = $null
function Assert-Picker($field, $count) {
    $rule = $guide.Range($field).Validation
    if ($rule.Type -ne 3 -or !$rule.InCellDropdown) { throw "$field dropdown unavailable" }
    $source = $guide.Range($rule.Formula1.TrimStart('='))
    if ($source.Rows.Count -ne $count) { throw "$field expected $count choices, got $($rule.Formula1)" }
    foreach ($cell in $source.Cells) {
        if ([string]::IsNullOrEmpty($cell.Value2)) { throw "$field empty choice at $($cell.Address())" }
    }
}
function Assert-Layout {
    $height = $guide.Range('A1').Height
    if ([math]::Abs($height - 28) -gt 1) { throw "Unexpected reception row height $height" }
    foreach ($r in 2,12,26,28) {
        if (!$guide.Rows.Item($r).Hidden) { throw "Unused row $r visible" }
    }
    foreach ($r in 8,14,27,98,104) {
        $line = $guide.Rows.Item($r)
        if (!$line.Hidden -and [math]::Abs($line.Height - 20) -gt 1) { throw "Heading $r height" }
    }
    foreach ($shape in $guide.Shapes) {
        if (!$shape.Visible) { continue }
        if ([string]::IsNullOrWhiteSpace($shape.AlternativeText)) { throw "Missing button description: $($shape.Name)" }
        if ($shape.Name -match '^choice_(slot|relation|visitors)_([0-9]+)$') {
            $first = @{ slot=29; relation=99; visitors=105 }[$Matches[1]]
            $expected = $first + [math]::Floor([int]$Matches[2] / 3)
            $col = 1 + 2 * ([int]$Matches[2] % 3)
            $area = $guide.Range($guide.Cells.Item([int]$expected,$col), $guide.Cells.Item([int]$expected,($col + 1)))
            $leftGap = $shape.Left - $area.Left
            $topGap = $shape.Top - $area.Top
            $rightGap = $area.Width - $shape.Width - $leftGap
            $bottomGap = $area.Height - $shape.Height - $topGap
            if ($shape.Placement -ne 2) { throw "Unanchored choice: $($shape.Name)" }
            foreach ($gap in $leftGap,$topGap,$rightGap,$bottomGap) {
                if ([math]::Abs($gap - 0.75) -gt 0.75) { throw "Misaligned $($shape.Name): gap $gap" }
            }
            if ($shape.TopLeftCell.Row -ne $expected) { throw "Button on wrong row: $($shape.Name)" }
        }
        $row = $shape.TopLeftCell
        if ($shape.Name -like 'choice_slot_*') {
            $actual = $shape.TextFrame.Characters().Text.Replace("`r", "").TrimStart([char[]]'✓ ')
            $expectedLabel = ([string]$row.Value2).Replace("`r", "").TrimStart([char[]]'✓ ')
            if ($shape.Height -lt 41 -or $actual -ne $expectedLabel -or
                $actual -notmatch "`nユニット:[^ ]+  従来:[^ ]+$") {
                throw "Incomplete slot button $($shape.Name) [$actual], expected [$expectedLabel]"
            }
        }
        if ($row.EntireRow.Hidden -or $shape.Top -lt $row.Top -or
            $shape.Top + $shape.Height -gt $row.Top + $row.Height + 0.5 -or
            $shape.Height -lt $row.Height - 6) { throw "Button outside its row: $($shape.Name)" }
    }
    foreach ($addr in 'B9','B15','B16','A29','A30','A31','E29','E30','E31') {
        $cell = $guide.Range($addr)
        if ($cell.EntireRow.Hidden) { continue }
        $expectedHeight = if ($cell.Row -ge 29) { 46 } elseif ($cell.Row -eq 15) { 30 } else { 32 }
        if ($cell.Text -match '^#+$' -or [math]::Abs($cell.Height - $expectedHeight) -gt 1) {
            throw "Clipped cell or uneven row: $addr"
        }
    }
}
function Assert-ReceptionProtected {
    if (!$guide.ProtectContents -or !$guide.ProtectDrawingObjects) { throw 'Reception protection missing' }
}
function Invoke-Choice($key) {
    Assert-ReceptionProtected
    $shape = $guide.Shapes.Item($key)
    if (!$shape.Visible -or $shape.OnAction -notlike '*ChooseReception') { throw "Choice unavailable: $key" }
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $renders = $excel.Run("'$($book.Name)'!TestChoice",$key)
    Write-Host "$key $($watch.ElapsedMilliseconds) ms"
    Assert-ReceptionProtected
    if (!$excel.EnableEvents -or !$excel.ScreenUpdating -or $excel.Calculation -ne $mode) { throw "Excel state changed after $key" }
    if ($renders -ne 0) { throw "$key rebuilt the reception sheet" }
    if (!$guide.Shapes.Item($key).TextFrame.Characters().Text.StartsWith('✓ ')) { throw "Missing selection mark: $key" }
    if ($key -like "choice_slot_*") { Assert-Layout }
}
function Assert-ResidentPane {
    $window = $excel.ActiveWindow
    if (!$window.FreezePanes -or $window.SplitRow -ne 4 -or $window.SplitColumn -ne 0 -or
        $window.Panes.Count -ne 2 -or $window.Panes.Item(1).VisibleRange.Row -ne 1) {
        throw 'Reception must freeze through the resident field only'
    }
}
function Assert-WindowMode($compact) {
    if ($compact) {
        if (!$excel.DisplayFullScreen -or $excel.DisplayFormulaBar -or $excel.DisplayStatusBar) {
            throw 'Compact view missing'
        }
    } elseif ($excel.DisplayFullScreen -ne $originalFullScreen -or
              $excel.DisplayFormulaBar -ne $originalFormula -or $excel.DisplayStatusBar -ne $originalStatus) {
        throw 'Previous Excel view not restored'
    }
}
function Invoke-Button($key) {
    Assert-Layout
    $shape = $guide.Shapes.Item($key)
    if (!$shape.Visible -or $shape.Height -lt 10 -or $shape.Width -lt 50 -or
        $shape.TopLeftCell.EntireRow.Hidden -or $shape.OnAction -notlike "*$key") {
        throw "Missing or collapsed button: $key"
    }
    $excel.Run("'$($book.Name)'!$key")
}
try {
    $db = Join-Path $temp 'db'
    [void][IO.Directory]::CreateDirectory($db)
    foreach ($dir in 'src','dist') {
        Copy-Item -LiteralPath (Join-Path $root $dir) -Destination $temp -Recurse
    }
    Copy-Item -LiteralPath (Join-Path $root 'sample_data/visit_policy.csv') -Destination $db
    $tomorrow = [datetime]::Today.AddDays(1).ToString('yyyy-MM-dd')
    $yesterday = [datetime]::Today.AddDays(-1).ToString('yyyy-MM-dd')
    # Yesterday + three clear days makes day +3 eligible, but that day is closed.
    $closedDay = [datetime]::Today.AddDays(3).ToString('yyyy-MM-dd')
    $fixtures = @{
        resident_master = @('1,山田太郎,ヤマダ タロウ,yamada taro,従来,alive,001',
                            '2,山田花子,ヤマダ ハナコ,yamada hanako,ユニット,end_of_life,',
                            '3,山本春,ヤマモト ハル,yamamoto haru,従来,alive,',
                            '4,山本夏,ヤマモト ナツ,yamamoto natsu,従来,alive,',
                            '5,未確五郎,ミカク ゴロウ,mikaku goro,従来,alive,')
        visit_schedule = @('1,,,09:00,17:00,ALL,open,,1-2','2,,,10:30,11:00,従来,slot,1,',
                           '3,,,11:00,11:30,従来,slot,1,',"4,$tomorrow,,13:00,13:30,従来,slot,1,",
                           "5,$closedDay,,09:00,17:00,ALL,closed,,")
        visit_reservations = @("$($tomorrow.Replace('-',''))1030aaM,3,山本春,$tomorrow,10:30,11:00,従来,子,1,booked,,",
                               "$($yesterday.Replace('-',''))1030aaM,5,未確五郎,$yesterday,10:30,11:00,従来,子,1,booked,,",
                               "$($yesterday.Replace('-',''))1100aaM,4,山本夏,$yesterday,11:00,11:30,従来,子,1,completed,,")
    }
    foreach ($name in $fixtures.Keys) {
        $header = Get-Content -LiteralPath (Join-Path $root "sample_data/$name.csv") -TotalCount 1 -Encoding UTF8
        [IO.File]::WriteAllLines((Join-Path $db "$name.csv"),[string[]](@($header)+$fixtures[$name]),[Text.Encoding]::UTF8)
    }
    # Only the disposable copy exposes the real save path without SaveCurrent's message box.
    $modulePath = Join-Path $temp 'src/vba/Database.bas'
    $source = [IO.File]::ReadAllText($modulePath)
    $source = $source.Replace('MsgBox "DBを読み込めませんでした: " & why, vbCritical', 'W(1).Range("B3").Value2 = "ERROR " & why')
    $source = $source.Replace('Private autoBusy As Boolean', "Private autoBusy As Boolean`r`nPrivate testRenders As Long`r`nPrivate testRead As Double, testDraw As Double, testStart As Double, testPaint As Double")
    $source = $source.Replace('    phase = "再計算"', '    testRenders = testRenders + 1: phase = "再計算"')
    # Measure the disposable copy only. The application never writes profiling logs.
    $source = $source.Replace('        ReadDb n', '        testStart = Timer: ReadDb n')
    $source = $source.Replace('        diskSnapshots(n) = ReadText(DbPath(n))', '        diskSnapshots(n) = ReadText(DbPath(n)): testRead = testRead + ElapsedMs(testStart)')
    $source = $source.Replace('    phase = "表示行"', '    testPaint = Timer: phase = "表示行"')
    $source = $source.Replace('    If sh.Range("V12").Value2 <>', '    testDraw = testDraw + ElapsedMs(testPaint): If sh.Range("V12").Value2 <>')
    # Inject one failure after painting, in the disposable workbook only.
    $source = $source.Replace('Private testRenders As Long', "Private testRenders As Long`r`nPrivate testFailPaint As Boolean")
    $source = $source.Replace('    pending(group) = v', "    pending(group) = v`r`n    If testFailPaint Then Err.Raise 5, , `"paint-test`"")
    $source += @'

Public Function TestFailedChoice(ByVal key As String) As Boolean
    On Error GoTo Failed
    testFailPaint = True
    ApplyChoice key
    testFailPaint = False
    Exit Function
Failed:
    testFailPaint = False
    TestFailedChoice = InStr(Err.Description, "paint-test") > 0 And Not autoBusy And pending(PickRelation) = "配偶者"
End Function

Private Function ElapsedMs(ByVal started As Double) As Double
    Dim elapsed As Double
    elapsed = Timer - started
    If elapsed < 0 Then elapsed = elapsed + 86400
    ElapsedMs = elapsed * 1000
End Function

Public Function TestMetrics() As String
    TestMetrics = "CSV read/parse/write to sheet " & Round(testRead) & " ms, layout/buttons " & Round(testDraw) & " ms"
    testRead = 0: testDraw = 0
End Function

Public Function TestFlush() As String
    On Error GoTo Failed
    FlushChoices
    Application.Calculate
    TestFlush = "OK"
    Exit Function
Failed:
    TestFlush = Err.Description
End Function

Public Function TestChoice(ByVal key As String) As Long
    testRenders = 0
    ApplyChoice key
    TestChoice = testRenders
End Function

Public Function TestSaveDb(ByVal n As Long) As String
    On Error GoTo Failed
    SaveDb n
    TestSaveDb = "OK"
    Exit Function
Failed:
    TestSaveDb = Err.Description
End Function
'@
    [IO.File]::WriteAllText($modulePath,$source,[Text.Encoding]::UTF8)
    & (Join-Path $temp 'src/build-windows.ps1')
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true
    $excel.AutomationSecurity = 2 # Follow the user's Excel macro policy.
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $originalFullScreen = $excel.DisplayFullScreen
    $originalFormula = $excel.DisplayFormulaBar
    $originalStatus = $excel.DisplayStatusBar
    $appPath = Join-Path $temp '面会管理.xlsm'
    $appHash = (Get-FileHash $appPath).Hash
    $book = $excel.Workbooks.Open($appPath)
    Write-Host "Workbook open: $($timer.ElapsedMilliseconds) ms"
    Write-Host ($excel.Run("'$($book.Name)'!TestMetrics"))
    $guide = $book.Worksheets.Item('受付')
    Assert-ResidentPane
    Assert-WindowMode $true
    Invoke-Button ToggleCompactView
    Assert-WindowMode $false
    Invoke-Button ToggleCompactView
    Assert-WindowMode $true
    $other = $excel.Workbooks.Add()
    try { Assert-WindowMode $false } finally { $other.Close($false) }
    $book.Activate()
    Assert-WindowMode $true
    $engine = $book.Worksheets.Item('氏名検索')
    if ($engine.Range('B3').Value2 -ne 'READY') { throw "Workbook_Open failed: $($engine.Range('B3').Value2)" }
    if ($engine.Range('B11').Formula -notlike '*NOW()*' -or $engine.Range('E40').Formula -like '*NOW()*') {
        throw 'Expected live commit time and cached slot time'
    }
    if ($engine.Range('AZ1').Value2 -ne [datetime]::Today.ToOADate()) { throw 'Wrong clock day' }
    foreach ($letter in 'L','M','N','O','P','Q','R','S') {
        $anchor = $engine.Range('A'+$letter+'8')
        if (!$anchor.HasArray -or $anchor.CurrentArray.Rows.Count -ne 1441) {
            throw "Missing capacity array in A$letter after Workbook_Open"
        }
    }
    if ($guide.Shapes.Item('DraftHint').Visible) { throw 'Unexpected initial guidance overlay' }
    $flag = $book.Worksheets.Item('制約設定').Range('A8:A20').Find('end_of_life_ignore_capacity').Offset(0,1)
    if ($flag.Value2 -isnot [string] -or $flag.Value2 -cne 'false') { throw 'Capacity setting was coerced' }
    if ($book.Worksheets.Item('入居者管理').Range('G8').Value2 -cne '001') { throw 'Room lost leading zeros' }
    if ($book.Worksheets.Item('日時管理').Range('I8').Value2 -cne '1-2') { throw 'Schedule note converted to date' }
    if ($book.ActiveSheet.Name -ne '受付') { throw 'Startup sheet is not reception' }
    $policyFile = Join-Path $db 'visit_policy.csv'
    foreach ($value in @($true,$false,'TRUE','False','true','false')) {
        $flag.NumberFormat = if ($value -is [bool]) { 'General' } else { '@' }
        $flag.Value2 = $value
        if ($value -is [bool] -and $flag.Value2 -isnot [bool]) { throw 'Boolean fixture failed' }
        $result = $excel.Run("'$($book.Name)'!TestSaveDb",4)
        if ($result -ne 'OK') { throw "Saving $value failed: $result" }
        $row = Import-Csv -LiteralPath $policyFile -Encoding UTF8 | Where-Object key -eq 'end_of_life_ignore_capacity'
        if ($row.value -cne ([string]$value).ToLowerInvariant()) { throw "Wrong CSV flag for $value" }
    }
    $before = (Get-FileHash -LiteralPath $policyFile).Hash
    foreach ($bad in 'yes','1','') {
        $flag.Value2 = $bad
        $result = $excel.Run("'$($book.Name)'!TestSaveDb",4)
        if ($result -notlike '*end_of_life_ignore_capacity*' -or (Get-FileHash -LiteralPath $policyFile).Hash -ne $before) {
            throw "Invalid setting was not safely rejected: $bad ($result)"
        }
    }
    $flag.Value2 = 'false'
    foreach ($n in 2,3,5) {
        $result = $excel.Run("'$($book.Name)'!TestSaveDb",$n)
        if ($result -ne 'OK') { throw "Saving sheet $n failed: $result" }
    }
    $note = $book.Worksheets.Item('日時管理').Range('I8')
    $note.NumberFormat = 'General'
    $note.Formula = '=1+1'
    if ($excel.Run("'$($book.Name)'!TestSaveDb",3) -notlike '*数式*') { throw 'Mixed formula range accepted' }
    $note.NumberFormat = '@'
    $note.Value2 = '1-2'
    $mode = $excel.Calculation
    $timer.Restart()
    $excel.Run("'$($book.Name)'!LoadAll")
    Write-Host "Database reload: $($timer.ElapsedMilliseconds) ms"
    if ($mode -ne $excel.Calculation) { throw 'Calculation mode changed on reload' }
    if ($engine.Range('B3').Value2 -ne 'READY' -or $flag.Value2 -cne 'false') { throw 'Policy reload failed' }
    if ([string]$book.Worksheets.Item('入居者管理').Range('G8').Value2 -cne '001' -or
        [string]$book.Worksheets.Item('日時管理').Range('I8').Value2 -cne '1-2') { throw 'Text lost on reload' }
    $visit = @(Import-Csv -LiteralPath (Join-Path $db 'visit_reservations.csv') -Encoding UTF8)[0]
    if ($visit.id -cne $fixtures.visit_reservations[0].Split(',')[0] -or $visit.date -ne $tomorrow -or
        $visit.start_time -ne '10:30' -or $visit.end_time -ne '11:00') { throw 'Visit ID/date/time changed' }
    Write-Host 'Excel DB round-trip tests passed.'
    if ($DbOnly) { return }
    Assert-Layout
    $todaySheet = $book.Worksheets.Item('本日の予定')
    $todaySheet.Activate()
    if ([string]$todaySheet.Range('A8').Value2 -notlike '*1030aaM') { throw 'Direct tab did not refresh today list' }
    $fromTab = [string]$todaySheet.Range('A8').Value2
    $guide.Activate()
    $excel.Run("'$($book.Name)'!ShowToday")
    if ([string]$todaySheet.Range('A8').Value2 -ne $fromTab) { throw 'Today tab and button differ' }
    $guide.Activate()
    foreach ($key in 'ChooseFourth','ChooseThird') {
        $guide.Range('B4').Value2 = '山'
        Assert-Picker B4 4
        Invoke-Button $key
        if ($key -eq 'ChooseFourth') {
            if ($engine.Range('H7').Value2 -ne [datetime]::Today.AddDays(3).ToOADate() -or
                $guide.Range('B15').Value2 -ne [datetime]::Today.AddDays(4).ToOADate() -or
                $guide.Range('B16').Value2) { throw 'Incorrect gap, closed day or slot preselection' }
        }
        if ($key -eq 'ChooseThird') {
            Assert-Picker B9 1
            if ($engine.Range('B13').Value2 -ne "$($tomorrow.Replace('-',''))1030aaM") { throw 'Wrong existing reservation' }
        } elseif ($engine.Range('L6').Value2 -ne 4) { throw 'Wrong fourth resident' }
    }
    $guide.Range('B4').Value2 = 'ヤマダ'
    Assert-Picker B4 2
    if ($guide.Range('M19').Value2 -or $guide.Range('M17').HasFormula -or $book.Worksheets.Item('入居者管理').Range('H8').HasFormula) {
        throw 'Search output is stale or still formula-driven'
    }
    Invoke-Button ChooseSecond
    if ($engine.Range('L6').Value2 -ne 2) { throw 'Wrong second resident' }
    Assert-Picker B17 96
    Assert-Picker B18 96
    [void]$excel.Run("'$($book.Name)'!TestMetrics")
    $timer.Restart()
    $guide.Range('B4').Value2 = 'yamada'
    Write-Host "Name search including layout: $($timer.ElapsedMilliseconds) ms"
    Write-Host ($excel.Run("'$($book.Name)'!TestMetrics"))
    if (!$excel.EnableEvents -or !$excel.ScreenUpdating -or $excel.Calculation -ne $mode) { throw 'Excel state changed after name search' }
    $timer.Restart()
    Invoke-Button ChooseFirst
    Write-Host "Resident selection and first available date: $($timer.ElapsedMilliseconds) ms"
    Write-Host ($excel.Run("'$($book.Name)'!TestMetrics"))
    if ($engine.Range('L6').Value2 -ne 1) { throw 'Wrong first resident' }
    $guide.Range('B15').Value2 = [datetime]::Today.AddDays(1).ToOADate()
    if ($engine.Range('AG8').Value2 -ne 1) { throw 'Stale daily booking count' }
    # One traditional booking [10:30,11:00). Both array endpoints and
    # the accumulated counts must be correct after changing dates.
    foreach ($col in 'AC','AD','AT') {
        foreach ($minute in 0,629,630,659,660,1439) {
            $expected = if ($minute -ge 630 -and $minute -lt 660) { 1 } else { 0 }
            $actual = $engine.Range($col + ($minute+8)).Value2
            if ($null -eq $actual -or $actual -ne $expected) { throw "Imos $col minute $minute got $actual" }
        }
    }
    if (!$engine.Range('AP8').HasArray -or $engine.Range('AP638').Value2 -ne 1 -or
        $engine.Range('AQ668').Value2 -ne 1) { throw 'Missing start/end histogram' }
    Assert-Picker B16 2
    Assert-Layout
    if (!$guide.Rows.Item(5).Hidden -or $guide.Range('B4').Value2 -notlike '*従来*通常*') { throw 'Canonical resident label missing' }
    foreach ($r in 16,19,20,21,22,23,109) {
        if (!$guide.Rows.Item($r).Hidden) { throw "Redundant row $r visible" }
    }
    if ($guide.Rows.Item(110).Hidden -or $guide.Shapes.Item('RegisterVisit').Visible -or $guide.Range('A110').Text -ne '時間枠を選択してください') { throw 'Initial guide missing' }
    $excel.ActiveWindow.Panes.Item(2).ScrollRow = 29
    Assert-ResidentPane
    if ($excel.ActiveWindow.Panes.Item(2).ScrollRow -lt 29) { throw 'Lower pane did not scroll' }
    $excel.Run("'$($book.Name)'!ShowGuide")
    Assert-ResidentPane
    if ($excel.ActiveWindow.Panes.Item(2).ScrollRow -gt 6) { throw 'Did not return to first visible details' }
    $stableTop = @{}
    foreach ($r in 29,98,99,104,105,110) { $stableTop[$r] = $guide.Rows.Item($r).Top }
    if ($guide.Range('E29').Text -notlike '*13:00～13:30*') { throw 'Time slot display is incomplete' }
    $hash = (Get-FileHash (Join-Path $db 'visit_reservations.csv')).Hash
    Invoke-Choice 'choice_slot_2'
    $hint = $guide.Shapes.Item('DraftHint')
    if (!$hint.Visible -or $hint.AlternativeText -ne '続柄を選択してください') { throw 'Relation guidance missing' }
    Assert-Picker B20 7
    Assert-Picker B21 3
    Invoke-Choice 'choice_relation_0'
    if (!$excel.Run("'$($book.Name)'!TestFailedChoice",'choice_relation_1')) { throw 'Choice rollback failed' }
    Assert-ReceptionProtected
    if (!$guide.Shapes.Item('choice_relation_0').TextFrame.Characters().Text.StartsWith('✓ ')) { throw 'Old relation not restored' }
    Invoke-Choice 'choice_relation_1'
    if ($guide.Shapes.Item('choice_relation_0').TextFrame.Characters().Text.StartsWith('✓ ')) { throw 'Stale relation selection' }
    if (!$hint.Visible -or $hint.AlternativeText -ne '人数を選択してください' -or $guide.Shapes.Item('RegisterVisit').Visible) { throw 'Visitors guidance missing' }
    Invoke-Choice 'choice_visitors_1'
    if ($hint.Visible -or !$guide.Shapes.Item('RegisterVisit').Visible) { throw 'Confirmation missing' }
    foreach ($cell in 'B16','B20','B21') {
        if ($guide.Range($cell).Value2) { throw "Selection wrote to $cell before confirmation" }
    }
    if ($hash -ne (Get-FileHash (Join-Path $db 'visit_reservations.csv')).Hash) { throw 'Selection changed CSV' }
    if ($excel.Run("'$($book.Name)'!TestFlush") -ne 'OK') { throw 'Choice transfer failed' }
    if (!$guide.Range('B16').Validation.Value -or $guide.Range('B20').Value2 -ne '子' -or
        $guide.Range('B21').Value2 -ne 2 -or $guide.Range('V10').Value2 -ne 1 -or
        [math]::Abs([double]$engine.Range('D10').Value2 - 13/24) -gt 0.000001 -or
        [math]::Abs([double]$engine.Range('F10').Value2 - 13.5/24) -gt 0.000001) {
        throw 'Choice values did not reach the original booking decision'
    }
    $guide.Range('B21').MergeArea.ClearContents()
    if ($guide.Shapes.Item('RegisterVisit').Visible) { throw 'Stale confirmation after clearing count' }
    $guide.Range('B21').Value2 = [double]2
    Invoke-Choice 'choice_visitors_2'
    Assert-Layout
    if (!$guide.Shapes.Item('RegisterVisit').Visible) { throw 'Confirmation hidden' }
    foreach ($r in $stableTop.Keys) {
        if ([math]::Abs($guide.Rows.Item($r).Top - $stableTop[$r]) -gt 0.5) { throw "Row $r moved on selection" }
    }
    $guide.Range('B15').Value2 = [datetime]::Today.AddDays(2).ToOADate()
    if ($engine.Range('AD638').Value2 -ne 0) { throw 'Stale occupancy on empty day' }
    if ($engine.Range('AG8').Value2 -ne 0) { throw 'Stale daily booking count' }
    Assert-Picker B16 2
    if ($guide.Range('B16').Value2 -or $guide.Shapes.Item('RegisterVisit').Visible) { throw 'Stale slot' }

    if ($guide.Range('B20').Value2 -or $guide.Range('B21').Value2 -or $hint.Visible) { throw 'Draft leaked across dates' }
    Invoke-Choice 'choice_visitors_0'
    Invoke-Choice 'choice_relation_1'
    Invoke-Choice 'choice_slot_0'
    if (!$guide.Shapes.Item('RegisterVisit').Visible) { throw 'Reverse-order selection failed' }
    $guide.Range('B4').Value2 = 'TARO　ヤマダ'
    if ($engine.Range('L6').Value2 -ne 1 -or $guide.Shapes.Item('RegisterVisit').Visible) { throw 'Compound search or draft reset failed' }
    $guide.Range('B4').Value2 = '見つからない氏名'
    if ($guide.Range('M17').Value2 -or $engine.Range('L6').Value2) { throw 'Empty search retained a resident' }

    # A visit left unconfirmed yesterday blocks new bookings until staff record it.
    $guide.Range('B4').Value2 = 'ミカク'
    if ($engine.Range('L6').Value2 -ne 5) { throw 'Unconfirmed resident not selected' }
    if ($engine.Range('L7').Value2 -ne '過去未確定あり') { throw "Past unconfirmed not blocking: $($engine.Range('L7').Value2)" }
    if ($guide.Rows.Item(8).Hidden -or [string]$guide.Range('C8').Value2 -notlike '*実績が未確定*') { throw 'Past unconfirmed message missing' }
    if ($guide.Shapes.Item('RegisterVisit').Visible) { throw 'Booking offered despite unconfirmed visit' }

    # Affiliation drop-downs follow visit_policy.csv (affiliations).
    $rules = @{ '入居者管理' = @('E8', '従来,ユニット'); '日時管理' = @('F8', 'ALL,従来,ユニット') }
    foreach ($sheet in $rules.Keys) {
        $rule = $book.Worksheets.Item($sheet).Range($rules[$sheet][0]).Validation
        if ($rule.Formula1 -ne $rules[$sheet][1]) { throw "$sheet affiliation list: $($rule.Formula1)" }
    }

    # Explicit output must update the button even after pending changes.
    $excel.Run("'$($book.Name)'!BackupNow")
    if ($guide.Shapes.Item('BackupNow').TextFrame.Characters().Text -notlike 'バックアップ（最終 *）') { throw 'Backup timestamp missing' }
    Assert-ReceptionProtected
    if (!(Test-Path -LiteralPath (Join-Path $temp 'backup/面会予定_最新.xlsx'))) { throw 'Backup workbook missing' }
    # Use the disposable app only. Excel may raise a COM error when VBA cancels SaveAs.
    $copyPath = Join-Path $temp 'blocked.xlsm'
    $book.Saved = $false
    try { $book.Save() } catch { Write-Host $_.Exception.Message }
    if ($book.Saved) { throw 'Save was accepted' }
    try { $book.SaveAs($copyPath,52) } catch { Write-Host $_.Exception.Message }
    if (Test-Path -LiteralPath $copyPath) { throw 'Save As was accepted' }
    $book.Saved = $false
    $book.Close()
    $book = $null
    Assert-WindowMode $false
    if ((Get-FileHash $appPath).Hash -ne $appHash) { throw 'Application file changed' }
    Write-Host 'Excel reception tests passed.'
} finally {
    if ($null -ne $excel) { $excel.EnableEvents = $false }
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}
