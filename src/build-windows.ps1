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
    $project.VBComponents.Item($book.CodeName).CodeModule.AddFromString("Private Sub Workbook_Open()`r`n    ShowGuide`r`n    LoadAll`r`nEnd Sub`r`nPrivate Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)`r`n    If Sh.Name = `"受付`" Then`r`n        If Not Intersect(Target, Sh.Range(`"B4:E5`")) Is Nothing Then HomeChanged`r`n    End If`r`nEnd Sub")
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
    $people.Range('E8:E507').FillDown()
    $schedule.Range('J8:K207').FillDown()
    $reservations.Range('J8:P3007').FillDown()
    $month.Range('A8:J3007').FillDown()
    $people.Range('A8:D507').ClearContents()
    $schedule.Range('A8:I207').ClearContents()
    $policy.Range('A8:C20').ClearContents()
    $reservations.Range('A8:I3007').ClearContents()
    $home.Range('B3').Value2 = 'NOT LOADED'
    $home.Range('L4:N4,L5:N5,O4,P5:R5').ClearContents()
    $guide.Range('B4:D4,B5:E5,D10,F10,H10,J10,B14:E14').ClearContents()
    $guide.Range('B10').Formula = '=TODAY()'
    function Add-Button($sheet, $address, $caption, $action) {
        $range = $sheet.Range($address)
        $btn = $sheet.Buttons().Add($range.Left + 1, $range.Top + 1, $range.Width - 2, $range.Height - 2)
        $btn.Caption = $caption; $btn.OnAction = $action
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
        @('A3:B3','全員の月間予定','ShowAllCalendar'), @('C3:D3','入居者管理','ShowPeople'),
        @('E3:F3','日時管理','ShowSchedule'), @('G3:H3','制約設定','ShowPolicy'),
        @('I3:K3','DB再読込','ReloadAll'), @('F5:G5','選択を確定','SelectPerson'),
        @('G7:I7','対象者カレンダー','ShowCalendar'), @('H8:K8','次回枠を検索・入力','NextAvailable'),
        @('B12:D12','予約登録','RegisterVisit'), @('H14:I14','状態更新','UpdateVisitStatus'),
        @('J14:K14','予約一覧','ShowVisits'), @('G18:K18','選択行の枠を入力','SelectSlot'))) {
        Add-Button $guide $entry[0] $entry[1] $entry[2]
    }
    $guide.Range('M:U').EntireColumn.Hidden = $true
    $reservations.Range('J:P').EntireColumn.Hidden = $true
    $cal.Range('H:N').EntireColumn.Hidden = $true
    $month.Range('I:J').EntireColumn.Hidden = $true
    try {
        $cal.PageSetup.PrintArea = '$A$1:$G$54'; $cal.PageSetup.Orientation = 2; $cal.PageSetup.PaperSize = 8; $cal.PageSetup.Zoom = $false; $cal.PageSetup.FitToPagesWide = 1; $cal.PageSetup.FitToPagesTall = 1
        $month.PageSetup.PrintArea = '$A$1:$H$7'; $month.PageSetup.Orientation = 2; $month.PageSetup.Zoom = $false; $month.PageSetup.FitToPagesWide = 1; $month.PageSetup.FitToPagesTall = $false; $month.PageSetup.PrintTitleRows = '$7:$7'
    } catch { Write-Warning 'Check printer / page setup manually.' }
    $guide.Range('B4:D4,B5:E5,B10,D10,F10,H10,J10,B14:E14,F14:G14').Locked = $false
    $people.Range('B8:D507').Locked = $false
    $schedule.Range('B8:I207').Locked = $false
    $policy.Range('B8:C20').Locked = $false
    $home.Range('L:U').EntireColumn.Hidden = $true
    $schedule.Range('L:N').EntireColumn.Hidden = $true
    $policy.Range('E:G').EntireColumn.Hidden = $true
    foreach($entry in @(@($guide,'B4'),@($guide,'B10'),@($guide,'D10'),@($guide,'F10'),@($guide,'J10'),@($schedule,'B8:B207'),@($schedule,'D8:E207'),@($schedule,'H8:H207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $false
    }
    foreach($entry in @(@($guide,'B5'),@($guide,'B14'),@($guide,'H10'),@($guide,'F14'),@($people,'C8:C507'),@($people,'D8:D507'),@($schedule,'C8:C207'),@($schedule,'F8:F207'),@($schedule,'G8:G207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $true
    }
    foreach($sheet in @($home,$people,$schedule,$policy,$reservations,$cal,$month,$guide)) {$sheet.Protect()}
    $guide.Activate()
    $home.Visible = 0
    $excel.ActiveWindow.Zoom = 85
    $book.SaveAs($output,52); $book.Close($false); $book = $null
    Write-Host "Built: $output"
} finally {
    if ($null -ne $book) {$book.Close($false)}
    if ($null -ne $excel) {$excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
