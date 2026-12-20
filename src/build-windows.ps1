param([switch]$Force)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$template = Join-Path (Join-Path $root 'dist') '面会管理_template.xlsx'
$output = Join-Path $root '面会管理.xlsm'
if ((Test-Path $output) -and -not $Force) { throw 'Output exists. Use -Force only to replace the application workbook.' }
$excel = $null; $book = $null
$stage = 'Excel起動'

# Pass ordinary strings through COM. Excel applies the legacy CSE formulas
# natively during LoadAll, before any reservation can be evaluated.
function Set-CapacitySources($sheet, [string]$file) {
    $arrays = Get-Content -Raw -Encoding UTF8 -LiteralPath $file | ConvertFrom-Json
    foreach ($letter in 'L','M','N','O','P','Q','R','S') {
        $column = 'A' + $letter
        $span = $column + '8:' + $column + '1448'
        $formula = [string]$arrays.$span
        if (!$formula.StartsWith('=FREQUENCY(') -or $formula.Length -gt 255) {
            throw "定員計算の配列数式が不正です ($span)"
        }
        # No leading '=': do not let Excel interpret it as a scalar formula.
        $sheet.Range($column + '5').Value2 = $formula.Substring(1)
    }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.AutomationSecurity = 3
    $excel.ScreenUpdating = $false; $excel.EnableEvents = $false
    $stage = 'テンプレート読込'
    $book = $excel.Workbooks.Open($template)
    $stage = 'VBA組込'
    try { $project = $book.VBProject } catch { $project = $null }
    if ($null -eq $project) { throw "ExcelでVBAの作成が許可されていません。管理者に「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」の設定を依頼し、作成後は元に戻してください。" }
    $module = $project.VBComponents.Add(1)
    $module.Name = 'Database'
    $module.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'vba\Database.bas'), [Text.Encoding]::UTF8))
    $events = @'
Private Sub Workbook_Open()
    ShowGuide
    LoadAll
    ShowGuide
    StartCompactView
End Sub

Private Sub Workbook_Activate()
    ApplyCompactView
End Sub

Private Sub Workbook_Deactivate()
    RestoreWindowView
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    ' The workbook is a disposable view. CSV commits and backup exports are separate.
    Cancel = True
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    StopCompactView
    BackupNow
    CancelScheduledBackup
    ' Suppress only this workbook's prompt, after the backup status has changed.
    Me.Saved = True
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    If Sh.Name = "月間カレンダー" Then CalendarSelection Target
End Sub
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    SyncVisitClock
    If Sh.Name = "月間カレンダー" Then RefreshCalendarNotes
    If Sh.Name = "本日の予定" Then TodayActivated
End Sub
Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    If Sh.Name = "本日の予定" And Target.CountLarge = 1 And Target.Row >= 8 And (Target.Column = 10 Or Target.Column = 11) Then
        Cancel = True
        TodayChoose Target.Row, Target.Column
    End If
End Sub
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Sh.Name = "受付" Then
        If Not Intersect(Target, Sh.Range("B4:F23")) Is Nothing Then HomeChanged Target
    ElseIf Sh.Name = "月間カレンダー" Then
        If Not Intersect(Target, Sh.Range("B3")) Is Nothing Then CalendarChanged
    End If
End Sub
'@
    $project.VBComponents.Item($book.CodeName).CodeModule.AddFromString($events)
    $stage = 'シート準備'
    $homeSheet = $book.Worksheets.Item('氏名検索')
    $people = $book.Worksheets.Item('入居者管理')
    $schedule = $book.Worksheets.Item('日時管理')
    $policy = $book.Worksheets.Item('制約設定')
    $reservations = $book.Worksheets.Item('予約管理')
    $cal = $book.Worksheets.Item('月間カレンダー')
    $month = $book.Worksheets.Item('月間予約一覧')
    $guide = $book.Worksheets.Item('受付')
    $today = $book.Worksheets.Add([Type]::Missing, $guide)
    $today.Name = "本日の予定"
    $excel.Calculation = -4135
    # Keep the final decision live. Large lists share the clock maintained by the VBA events.
    $dayRef = "'氏名検索'!" + '$AZ$1'
    $timeRef = "'氏名検索'!" + '$AZ$2'
    # UpdateClock initializes both values on open.
    $homeSheet.Range('AZ1:AZ2').ClearContents()
    $stage = 'セル数式読込'
    $formulas = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'formulas.json') | ConvertFrom-Json
    foreach($sheetEntry in $formulas.PSObject.Properties) {
        $target = $book.Worksheets.Item($sheetEntry.Name)
        $groups = $sheetEntry.Value.PSObject.Properties | Group-Object { $_.Name -replace '[0-9]+$','' }
        foreach($group in $groups) {
            $entries = @($group.Group | Sort-Object { [int]($_.Name -replace '^[A-Z]+','') })
            $i = 0
            while($i -lt $entries.Count) {
                $j = $i + 1
                while($j -lt $entries.Count -and [int]($entries[$j].Name -replace '^[A-Z]+','') -eq (1 + [int]($entries[$j-1].Name -replace '^[A-Z]+',''))) {$j++}
                $length = $j-$i
                $arr = New-Object 'object[,]' $length,1
                for($k=0;$k -lt $length;$k++) {
                    $entry = $entries[$i+$k]
                    $formula = $entry.Value.Replace('TODAY()', $dayRef)
                    if ($sheetEntry.Name -ne '氏名検索' -or $entry.Name -ne 'B11') {
                        $formula = $formula.Replace('NOW()', $timeRef)
                    }
                    $arr[$k,0] = [string]$formula
                }
                $span = $entries[$i].Name + ':' + $entries[$j-1].Name
                $stage = "セル数式 $($sheetEntry.Name) $span"
                $range = $target.Range($span)
                if ($length -eq 1) {
                    $range.Formula = [string]$arr[0,0]
                } else {
                    $range.Formula = $arr
                }
                $i=$j
            }
        }
    }
    $stage = '検索・集計列の準備'
    # Excel supplies ranks, exact match and the packed picker from the VBA index.
    # Clear template formulas as well as those supplied by formulas.json.
    $people.Range('H8:I507').ClearContents()
    $guide.Range('M17:M516,V4,V40:V539').ClearContents()
    $guide.Range('M17:M516').NumberFormat = '@'
    $schedule.Range('J8:K207').FillDown()
    $schedule.Range('O8:Q207').FillDown()
    $homeSheet.Range('AA8:AF1447').FillDown()
    $reservations.Range('M8:U3007').FillDown()
    $reservations.Range('V8:V3007').FillDown()
    $homeSheet.Range('AK8:AK1447').FillDown()
    $stage = '定員計算の準備'
    Set-CapacitySources $homeSheet (Join-Path $PSScriptRoot 'capacity_arrays.json')
    $stage = '集計列の展開と入力欄初期化'
    $homeSheet.Range('AT8:AT1447').FillDown()
    $month.Range('A8:J3007').FillDown()
    $people.Range('A8:G507').ClearContents()
    $schedule.Range('A8:I207').ClearContents()
    $policy.Range('A8:C20').ClearContents()
    $reservations.Range('A8:L3007').ClearContents()
    $homeSheet.Range('B3').Value2 = 'NOT LOADED'
    $homeSheet.Range('L4:N4,L5:N5,O4,P5:R5').ClearContents()
    $guide.Range('B4:F4,B9:F9,B16:F18,B20:F21').ClearContents()
    $guide.Range('B15:F15').ClearContents()
    $stage = '受付レイアウト'
    # Finalize geometry before adding any controls (including the toolbar).
    # Use the role-specific heights from the common template before anchoring controls.
    $guide.Range('A2,A12,A26,A28').EntireRow.Hidden = $true
    $guide.Range('A:A').ColumnWidth = 26
    $guide.Range('B:F').ColumnWidth = 19
    $guide.Range('A1:F228').VerticalAlignment = -4108
    $guide.Range('A29:F228').WrapText = $true
    $guide.Range('A3:F3,E6:F6').ClearContents()
    function Add-Button($sheet, $address, $caption, $action, $name = $action) {
        $script:stage = "ボタン $name ($address)"
        $range = $sheet.Range($address)
        $gap = if ($sheet.Name -eq '受付') { 2 } else { 1 }
        if ($action -eq 'ChooseReception') { $gap = 0.75 }
        $btn = $sheet.Buttons().Add($range.Left + $gap, $range.Top + $gap, $range.Width - 2*$gap, $range.Height - 2*$gap)
        if ($sheet.Name -eq '受付') { $btn.Font.Size = 10 }
        $btn.Caption = $caption; $btn.OnAction = $action; $btn.Name = $name
        $alt = if ($caption) { $caption } elseif ($action -eq 'ChooseReception') { '受付の選択候補' } else { '対象者を選択' }
        $sheet.Shapes.Item($name).AlternativeText = $alt
        $btn.Placement = 1
        if ($sheet.Name -eq '受付' -and $range.Row -ge 6) {
            # Avoid collapsing controls when hiding their rows.
            $btn.Placement = 3
            $btn.Visible = $false
        }
    }
    foreach($sheet in @($people,$schedule)) {
        Add-Button $sheet 'B4' '新規追加' 'AddCurrent'
        Add-Button $sheet 'C4' 'DB保存' 'SaveCurrent'
        Add-Button $sheet 'D4' '戻る' 'ShowHome'
    }
    $policy.Range('B4').ClearContents()
    Add-Button $policy 'C4' 'DB保存' 'SaveCurrent'
    Add-Button $policy 'D4' '戻る' 'ShowHome'
    $reservations.Range('B4:C4').ClearContents()
    Add-Button $reservations 'D4' '戻る' 'ShowHome'
    Add-Button $cal 'C1' '前月' 'CalendarPrevious'
    Add-Button $cal 'F1' '今月' 'CalendarMonth'
    Add-Button $cal 'D1' '今日に戻る' 'CalendarToday'
    Add-Button $cal 'E1' '翌月' 'CalendarNext'
    Add-Button $cal 'G3' '氏名検索へ' 'ShowHome'
    Add-Button $cal 'G4' '全件一覧' 'ShowMonthlyList'
    Add-Button $month 'H3' 'カレンダーへ' 'ShowCalendar'
    foreach($sheet in @($people,$schedule,$policy,$reservations,$cal,$month)) { Add-Button $sheet 'A1:B1' '受付へ' 'ShowGuide' }
    foreach($entry in @(
        @('A3','全員の月間予定','ShowAllCalendar'), @('B3','入居者管理','ShowPeople'),
        @('C3','日時管理','ShowSchedule'), @('D3','制約設定','ShowPolicy'),
        @('E3','予約一覧','ShowVisits'), @('F3','DB再読込','ReloadAll'),
        @('E6:F6','対象者の予定','ShowCalendar'),
        @('A110:D110','予約を確定','RegisterVisit'), @('D11:F11','予約をキャンセル','CancelVisit'))) {
        Add-Button $guide $entry[0] $entry[1] $entry[2]
    }
    foreach($item in @(@('slot',29,24),@('relation',99,12),@('visitors',105,12))) {
        for($i=0;$i -lt $item[2];$i++) {
            $r = $item[1] + [int][Math]::Floor($i/3)
            $c = [int]($i%3)*2
            $addr = ([string][char](65+$c)) + $r + ':' + ([string][char](66+$c)) + $r
            Add-Button $guide $addr '' 'ChooseReception' ('choice_'+$item[0]+'_'+$i)
        }
    }
    $stage = '本日の予定'
    $today.Range("A2").Value2 = "本日の予定・過去未確定"
    $today.Range("A5").Value2 = "未・済をダブルクリック。行を選んで上のボタンでも操作できます。"
    $headers = @("予約ID","日付","開始","終了","氏名","所属","続柄","人数","状態","未","済")
    for ($j=0;$j -lt $headers.Length;$j++) {$today.Cells.Item(7,$j+1).Value2=$headers[$j]}
    $today.Range("A7:K7").Interior.Color = 5851685
    $today.Range("A7:K7").Font.Color = 16777215
    $today.Range("A:K").ColumnWidth = 15
    $today.Range("A:A").ColumnWidth = 23
    $today.Range("E:E").ColumnWidth = 25
    $today.Range("B8:B3007").NumberFormat = "yyyy-mm-dd"
    $today.Range("C8:D3007").NumberFormat = "hh:mm"
    Add-Button $today "A3:B3" "受付へ" "ShowGuide"
    $today.Range("J:K").ColumnWidth = 8
    Add-Button $today "C3:D3" "未に戻す" "TodayPending"
    Add-Button $today "E3:F3" "来訪を確認" "TodayCompleted"
    Add-Button $today "G3:I3" "来訪なし" "TodayNoShow"
    Add-Button $guide "A1" "本日の予定" "ShowToday"
    Add-Button $guide "B1" "表示切替" "ToggleCompactView"
    $stage = '日付・入力規則の設定'
    $people.Range('H:I').EntireColumn.Hidden = $true
    $guide.Range('G:AA').EntireColumn.Hidden = $true
    $reservations.Range('M:V').EntireColumn.Hidden = $true
    $cal.Range('H:U').EntireColumn.Hidden = $true
    $month.Range('I:J').EntireColumn.Hidden = $true
    try {
        $cal.PageSetup.PrintArea = '$A$1:$G$54'; $cal.PageSetup.Orientation = 2; $cal.PageSetup.PaperSize = 8; $cal.PageSetup.Zoom = $false; $cal.PageSetup.FitToPagesWide = 1; $cal.PageSetup.FitToPagesTall = 1
        $month.PageSetup.PrintArea = '$A$1:$H$7'; $month.PageSetup.Orientation = 2; $month.PageSetup.Zoom = $false; $month.PageSetup.FitToPagesWide = 1; $month.PageSetup.FitToPagesTall = $false; $month.PageSetup.PrintTitleRows = '$7:$7'
    } catch { Write-Warning 'Check printer / page setup manually.' }
    # Restore formats after formula transfer and FillDown, including blank rows.
    $guide.Range('B13:C13,Q40:Q129').NumberFormat = 'yyyy-mm-dd'
    $guide.Range('B15:F15').NumberFormat = '[$-411]yyyy/mm/dd"（"ddd"）"'
    $guide.Range('B17:F18,R40:S239').NumberFormat = '[h]:mm'
    $homeSheet.Range('P5,B10,D7,H7,U6,G17:G36,O40:O129').NumberFormat = 'yyyy-mm-dd'
    $reservations.Range('D8:D3007').NumberFormat = 'yyyy-mm-dd'
    $reservations.Range('E8:F3007').NumberFormat = '[h]:mm'
    $schedule.Range('B8:B207,L8:L97').NumberFormat = 'yyyy-mm-dd'
    $schedule.Range('D8:E207,M8:M296').NumberFormat = '[h]:mm'
    $month.Range('B3,D3,A8:A3007').NumberFormat = 'yyyy-mm-dd'
    $month.Range('B8:C3007').NumberFormat = '[h]:mm'
    $cal.Range('B3,D3,D4').NumberFormat = 'yyyy-mm-dd'
    foreach ($dayRow in 7,15,23,31,39,47) {
        $cal.Range("A${dayRow}:G${dayRow}").NumberFormat = 'm/d'
    }
    $cal.Range('B3').Locked = $false
    $guide.Range('B4:F4,B9:F9,B15:F18,B20:F21').Locked = $false
    $people.Range('B8:G507').Locked = $false
    # Prevent Excel from coercing CSV labels, codes and timestamps into numbers or dates.
    $people.Range('B8:G507').NumberFormat = '@'
    $schedule.Range('C8:C207,F8:G207,I8:I207').NumberFormat = '@'
    $policy.Range('A8:A20,C8:C20').NumberFormat = '@'
    $reservations.Range('A8:A3007,C8:C3007,G8:H3007,J8:L3007').NumberFormat = '@'
    $schedule.Range('B8:I207').Locked = $false
    $policy.Range('B8:C20').Locked = $false
    $homeSheet.Range('L:U').EntireColumn.Hidden = $true
    $schedule.Range('L:Q').EntireColumn.Hidden = $true
    $policy.Range('E:G').EntireColumn.Hidden = $true
    foreach($entry in @(@($guide,'B4'),@($guide,'B15'),@($guide,'B17'),@($guide,'B18'),@($schedule,'B8:B207'),@($schedule,'D8:E207'),@($schedule,'H8:H207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $false
    }
    foreach($entry in @(@($guide,'B9'),@($guide,'B16'),@($guide,'B20'),@($guide,'B21'),@($people,'E8:E507'),@($people,'F8:F507'),@($schedule,'C8:C207'),@($schedule,'F8:F207'),@($schedule,'G8:G207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $true
    }
    Add-Button $guide "E1:F1" "バックアップ（未出力）" "BackupNow"
    Add-Button $guide "B11:C11" "予約を変更" "StartChange"
    Add-Button $guide "A24:C24" "" "ChooseFirst"
    Add-Button $guide "D24:F24" "" "ChooseSecond"
    Add-Button $guide "A25:C25" "" "ChooseThird"
    Add-Button $guide "D25:F25" "" "ChooseFourth"
    $stage = 'シート保護'
    $guide.Rows("24:25").Hidden = $true
    $guide.Range("X4").ClearContents()
    $guide.Range("X:X").EntireColumn.Hidden = $true
    foreach($sheet in @($homeSheet,$people,$schedule,$policy,$reservations,$cal,$month,$guide,$today)) {$sheet.Protect()}
    $guide.Activate()
    $homeSheet.Visible = 0
    $excel.ActiveWindow.Zoom = 100
    $stage = '再計算'
    # Keep events off in this dedicated build instance through SaveAs and Close.
    $excel.Calculation = -4105; $excel.CalculateFull()
    $stage = 'Excelファイル保存'
    $book.SaveAs($output,52)
    $book.Close($false)
    $book = $null
    Write-Host "Built: $output"
} catch {
    $line = $_.InvocationInfo.ScriptLineNumber
    $message = $_.Exception.Message
    throw "Excel作成失敗（$stage、build-windows.ps1 $line 行） $message"
} finally {
    # Cleanup must not mask the error reported by the build.
    if ($null -ne $book) {try { $book.Close($false) } catch { Write-Warning $_.Exception.Message }}
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { Write-Warning $_.Exception.Message }
        if ([Runtime.InteropServices.Marshal]::IsComObject($excel)) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
        }
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
