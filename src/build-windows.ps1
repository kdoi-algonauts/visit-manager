param([switch]$Force)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$template = Join-Path (Join-Path $root 'dist') '面会管理_template.xlsx'
$output = Join-Path $root '面会管理.xlsm'
if ((Test-Path $output) -and -not $Force) { throw 'Output exists. Use -Force only to replace the application workbook.' }
$excel = $null; $book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open($template)
    $project = $book.VBProject
    $module = $project.VBComponents.Add(1)
    $module.Name = 'Database'
    $module.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'vba\Database.bas'), [Text.Encoding]::UTF8))
    $project.VBComponents.Item($book.CodeName).CodeModule.AddFromString("Private Sub Workbook_Open()`r`n    ShowGuide`r`n    LoadAll`r`nEnd Sub`r`nPrivate Sub Workbook_BeforeClose(Cancel As Boolean)`r`n    BackupNow`r`nEnd Sub`r`nPrivate Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)`r`n    If Sh.Name = `"受付`" Then`r`n        If Not Intersect(Target, Sh.Range(`"B4:F23`")) Is Nothing Then HomeChanged`r`n    End If`r`nEnd Sub")
    $home = $book.Worksheets.Item('氏名検索')
    $people = $book.Worksheets.Item('入居者管理')
    $schedule = $book.Worksheets.Item('日時管理')
    $policy = $book.Worksheets.Item('制約設定')
    $reservations = $book.Worksheets.Item('予約管理')
    $cal = $book.Worksheets.Item('月間カレンダー')
    $month = $book.Worksheets.Item('月間予約一覧')
    $guide = $book.Worksheets.Item('受付')
    $formulas = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'formulas.json') | ConvertFrom-Json
    foreach($sheetEntry in $formulas.PSObject.Properties) {
        $target = $book.Worksheets.Item($sheetEntry.Name)
        foreach($formula in $sheetEntry.Value.PSObject.Properties) {
            $target.Range($formula.Name).Formula = $formula.Value
        }
    }
    $people.Range('F8:F507').FillDown()
    $schedule.Range('J8:K207').FillDown()
    $reservations.Range('K8:Q3007').FillDown()
    $month.Range('A8:J3007').FillDown()
    $people.Range('A8:E507').ClearContents()
    $schedule.Range('A8:I207').ClearContents()
    $policy.Range('A8:C20').ClearContents()
    $reservations.Range('A8:J3007').ClearContents()
    $home.Range('B3').Value2 = 'NOT LOADED'
    $home.Range('L4:N4,L5:N5,O4,P5:R5').ClearContents()
    $guide.Range('B4:F4,B9:F9,B16:F18,B20:F21').ClearContents()
    $guide.Range('B15').Formula = '=TODAY()'
    function Add-Button($sheet, $address, $caption, $action) {
        $range = $sheet.Range($address)
        $btn = $sheet.Buttons().Add($range.Left + 1, $range.Top + 1, $range.Width - 2, $range.Height - 2)
        $btn.Caption = $caption; $btn.OnAction = $action; $btn.Name = $action; $btn.Placement = 1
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
    Add-Button $cal 'G3' '氏名検索へ' 'ShowHome'
    Add-Button $cal 'G4' '全件一覧' 'ShowMonthlyList'
    Add-Button $month 'H3' 'カレンダーへ' 'ShowCalendar'
    foreach($sheet in @($people,$schedule,$policy,$reservations,$cal,$month)) { Add-Button $sheet 'A1:B1' '受付へ' 'ShowGuide' }
    foreach($entry in @(
        @('A3','全員の月間予定','ShowAllCalendar'), @('B3','入居者管理','ShowPeople'),
        @('C3','日時管理','ShowSchedule'), @('D3','制約設定','ShowPolicy'),
        @('E3','予約一覧','ShowVisits'), @('F3','DB再読込','ReloadAll'),
        @('E6:F6','対象者の予定','ShowCalendar'), @('E13:F13','最短日を入力','NextAvailable'),
        @('B23:F23','予約登録','RegisterVisit'), @('B11:F11','状態更新','UpdateVisitStatus'))) {
        Add-Button $guide $entry[0] $entry[1] $entry[2]
    }
    $people.Range('F:F').EntireColumn.Hidden = $true
    $guide.Range('G:W').EntireColumn.Hidden = $true
    $reservations.Range('K:Q').EntireColumn.Hidden = $true
    $cal.Range('H:N').EntireColumn.Hidden = $true
    $month.Range('I:J').EntireColumn.Hidden = $true
    try {
        $cal.PageSetup.PrintArea = '$A$1:$G$54'; $cal.PageSetup.Orientation = 2; $cal.PageSetup.PaperSize = 8; $cal.PageSetup.Zoom = $false; $cal.PageSetup.FitToPagesWide = 1; $cal.PageSetup.FitToPagesTall = 1
        $month.PageSetup.PrintArea = '$A$1:$H$7'; $month.PageSetup.Orientation = 2; $month.PageSetup.Zoom = $false; $month.PageSetup.FitToPagesWide = 1; $month.PageSetup.FitToPagesTall = $false; $month.PageSetup.PrintTitleRows = '$7:$7'
    } catch { Write-Warning 'Check printer / page setup manually.' }
    $guide.Range('B4:F4,B9:F9,B10:F10,B15:F18,B20:F21').Locked = $false
    $people.Range('B8:E507').Locked = $false
    $schedule.Range('B8:I207').Locked = $false
    $policy.Range('B8:C20').Locked = $false
    $home.Range('L:U').EntireColumn.Hidden = $true
    $schedule.Range('L:N').EntireColumn.Hidden = $true
    $policy.Range('E:G').EntireColumn.Hidden = $true
    foreach($entry in @(@($guide,'B4'),@($guide,'B15'),@($guide,'B17'),@($guide,'B18'),@($guide,'B21'),@($schedule,'B8:B207'),@($schedule,'D8:E207'),@($schedule,'H8:H207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $false
    }
    foreach($entry in @(@($guide,'B9'),@($guide,'B10'),@($guide,'B16'),@($guide,'B20'),@($people,'D8:D507'),@($people,'E8:E507'),@($schedule,'C8:C207'),@($schedule,'F8:F207'),@($schedule,'G8:G207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $true
    }
    $guide.Range("A24").Value2 = "バックアップ"
    $guide.Range("B24:F24").Merge()
    $guide.Range("B24").Value2 = "未出力"
    foreach($sheet in @($home,$people,$schedule,$policy,$reservations,$cal,$month,$guide)) {$sheet.Protect()}
    $guide.Activate()
    $home.Visible = 0
    $excel.ActiveWindow.Zoom = 100
    $book.SaveAs($output,52); $book.Close($false); $book = $null
    Write-Host "Built: $output"
} finally {
    if ($null -ne $book) {$book.Close($false)}
    if ($null -ne $excel) {$excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
