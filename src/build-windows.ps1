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
    $project.VBComponents.Item($book.CodeName).CodeModule.AddFromString("Private Sub Workbook_Open()`r`n    ShowGuide`r`n    LoadAll`r`nEnd Sub`r`nPrivate Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)`r`n    If Sh.Name = `"氏名検索`" Then`r`n        If Not Intersect(Target, Sh.Range(`"B4`")) Is Nothing Then HomeChanged`r`n    End If`r`nEnd Sub")
    $home = $book.Worksheets.Item('氏名検索')
    $people = $book.Worksheets.Item('入居者管理')
    $schedule = $book.Worksheets.Item('日時管理')
    $policy = $book.Worksheets.Item('制約設定')
    $reservations = $book.Worksheets.Item('予約管理')
    $cal = $book.Worksheets.Item('月間カレンダー')
    $month = $book.Worksheets.Item('月間予約一覧')
    $guide = $book.Worksheets.Item('受付ガイド')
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
    $home.Range('B4,L4,M4,L5,M5,N5,O4,P5:R5').ClearContents()
    $home.Range('B10').Formula = '=TODAY()'
    $home.Range('D10').ClearContents(); $home.Range('F10').ClearContents()
    $home.Range('H10').ClearContents(); $home.Range('J10').ClearContents()
    $home.Range('B13').ClearContents()
    function Add-Button($sheet, $address, $caption, $action) {
        $range = $sheet.Range($address)
        $btn = $sheet.Buttons().Add($range.Left + 1, $range.Top + 1, $range.Width - 2, $range.Height - 2)
        $btn.Caption = $caption; $btn.OnAction = $action
    }
    foreach($entry in @(
        @('I3:K3','月間カレンダー','ShowCalendar'), @('F4:G4','候補を選択','SelectPerson'), @('H4:K4','次回枠を検索・入力','NextAvailable'), @('A12:B12','予約登録','RegisterVisit'), @('C12:D12','DB再読込','ReloadAll'),
        @('E12:F12','入居者管理','ShowPeople'), @('G12:H12','日時管理','ShowSchedule'),
        @('I12:K12','制約設定','ShowPolicy'), @('E13:F13','状態更新','UpdateVisitStatus'),
        @('G13:H13','予約一覧','ShowVisits'), @('I13:K13','枠を選択','SelectSlot'))) {
        Add-Button $home $entry[0] $entry[1] $entry[2]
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
    foreach($sheet in @($home,$people,$schedule,$policy,$reservations,$cal,$month)) { Add-Button $sheet 'A1:B1' '受付ガイドへ' 'ShowGuide' }
    Add-Button $guide 'A8:D9' '氏名検索を開く' 'ShowHome'
    Add-Button $guide 'F8:H9' '月間カレンダーを開く' 'ShowAllCalendar'
    Add-Button $guide 'J8:L9' '入居者管理' 'ShowPeople'
    Add-Button $guide 'J12:L13' '日時管理' 'ShowSchedule'
    Add-Button $guide 'J16:L17' '制約設定' 'ShowPolicy'
    $reservations.Range('J:P').EntireColumn.Hidden = $true
    $cal.Range('H:N').EntireColumn.Hidden = $true
    $month.Range('I:J').EntireColumn.Hidden = $true
    try {
        $cal.PageSetup.PrintArea = '$A$1:$G$54'; $cal.PageSetup.Orientation = 2; $cal.PageSetup.PaperSize = 8; $cal.PageSetup.Zoom = $false; $cal.PageSetup.FitToPagesWide = 1; $cal.PageSetup.FitToPagesTall = 1
        $month.PageSetup.PrintArea = '$A$1:$H$7'; $month.PageSetup.Orientation = 2; $month.PageSetup.Zoom = $false; $month.PageSetup.FitToPagesWide = 1; $month.PageSetup.FitToPagesTall = $false; $month.PageSetup.PrintTitleRows = '$7:$7'
    } catch { Write-Warning 'Check printer / page setup manually.' }
    $home.Range('B4,B10,D10,F10,H10,J10,B13,D13').Locked = $false
    $people.Range('B8:D507').Locked = $false
    $schedule.Range('B8:I207').Locked = $false
    $policy.Range('B8:C20').Locked = $false
    $home.Range('L:U').EntireColumn.Hidden = $true
    $schedule.Range('L:N').EntireColumn.Hidden = $true
    $policy.Range('E:G').EntireColumn.Hidden = $true
    foreach($entry in @(@($home,'B4'),@($home,'B10'),@($home,'D10'),@($home,'F10'),@($home,'J10'),@($home,'B13'),@($schedule,'B8:B207'),@($schedule,'D8:E207'),@($schedule,'H8:H207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $false
    }
    foreach($entry in @(@($home,'H10'),@($home,'D13'),@($people,'C8:C507'),@($people,'D8:D507'),@($schedule,'C8:C207'),@($schedule,'F8:F207'),@($schedule,'G8:G207'))) {
        $entry[0].Range($entry[1]).Validation.ShowError = $true
    }
    foreach($sheet in @($home,$people,$schedule,$policy,$reservations,$cal,$month,$guide)) {$sheet.Protect()}
    $guide.Activate()
    $book.SaveAs($output,52); $book.Close($false); $book = $null
    Write-Host "Built: $output"
} finally {
    if ($null -ne $book) {$book.Close($false)}
    if ($null -ne $excel) {$excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)}
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
