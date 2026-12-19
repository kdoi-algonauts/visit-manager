Option Explicit
#If VBA7 Then
Private Declare PtrSafe Function MoveFileExW Lib "kernel32" (ByVal src As LongPtr, ByVal dst As LongPtr, ByVal flags As Long) As Long
#Else
Private Declare Function MoveFileExW Lib "kernel32" (ByVal src As Long, ByVal dst As Long, ByVal flags As Long) As Long
#End If
Private snapshots(2 To 5) As String
Private loaded As Boolean
Private autoBusy As Boolean

Private Function W(ByVal n As Long) As Worksheet
    Set W = ThisWorkbook.Worksheets(Choose(n, "氏名検索", "入居者管理", "日時管理", "制約設定", "予約管理", "月間カレンダー", "月間予約一覧", "受付"))
End Function
Private Function CurrentSheetNumber() As Long
    Dim n As Long
    For n = 1 To 8
        If ActiveSheet.Name = W(n).Name Then CurrentSheetNumber = n: Exit Function
    Next
End Function
Private Function DbName(ByVal n As Long) As String
    DbName = Choose(n - 1, "resident_master.csv", "visit_schedule.csv", "visit_policy.csv", "visit_reservations.csv")
End Function
Private Function Header(ByVal n As Long) As String
    Header = Choose(n - 1, "id,name,affiliation,status", "id,date,day_of_week,start_time,end_time,affiliation,rule_type,capacity,description", "key,value,description", "id,resident_id,date,start_time,end_time,affiliation_at_booking,relationship,visitors_count,status")
End Function
Private Function LastRow(ByVal n As Long) As Long
    LastRow = Choose(n - 1, 507, 207, 20, 3007)
End Function
Private Function NCols(ByVal n As Long) As Long
    NCols = Choose(n - 1, 4, 9, 3, 9)
End Function
Private Function DbPath(ByVal n As Long) As String
    If Len(ThisWorkbook.Path) = 0 Or InStr(ThisWorkbook.Path, "://") > 0 Then Err.Raise 5, , "Local/shared folder required."
    DbPath = ThisWorkbook.Path & "\db\" & DbName(n)
End Function
Private Sub GuardWrite()
    If ThisWorkbook.ReadOnly Then Err.Raise 5, , "Read-only workbook: CSV update disabled."
    If Not loaded Then Err.Raise 5, , "Load CSV files first."
End Sub
Private Function ReadText(ByVal p As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile p
    ReadText = st.ReadText
    st.Close
End Function
Private Sub WriteText(ByVal p As String, ByVal s As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText s: st.SaveToFile p, 2: st.Close
End Sub
Private Function QuoteCsv(ByVal s As String) As String
    QuoteCsv = """" & Replace(s, """", """""") & """"
End Function
Private Function ParseLine(ByVal s As String, ByVal count As Long) As Variant
    Dim f() As String, i As Long, j As Long, q As Boolean, fin As Boolean, ch As String
    ReDim f(1 To count): j = 1
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If q Then
            If ch = """" Then
                If Mid$(s, i + 1, 1) = """" Then
                    f(j) = f(j) & """": i = i + 1
                Else
                    q = False: fin = True
                End If
            Else
                f(j) = f(j) & ch
            End If
        ElseIf ch = "," Then
            j = j + 1
            If j > count Then Err.Raise 5, , "Too many CSV columns."
            fin = False
        ElseIf fin Then
            Err.Raise 5, , "Invalid CSV quoting."
        ElseIf ch = """" Then
            If Len(f(j)) Then Err.Raise 5, , "Invalid quote."
            q = True
        Else
            f(j) = f(j) & ch
        End If
    Next
    If q Or j <> count Then Err.Raise 5, , "Invalid CSV line."
    ParseLine = f
End Function
Private Function DateCol(ByVal n As Long, ByVal c As Long) As Boolean
    DateCol = (n = 3 And c = 2) Or (n = 5 And c = 3)
End Function
Private Function TimeCol(ByVal n As Long, ByVal c As Long) As Boolean
    TimeCol = (n = 3 Or n = 5) And (c = 4 Or c = 5)
End Function
Private Function IntCol(ByVal n As Long, ByVal c As Long) As Boolean
    IntCol = (n <> 4 And c = 1) Or (n = 3 And c = 8) Or (n = 5 And (c = 2 Or c = 8))
End Function
Private Function StatusText(ByVal s As String, ByVal toLabel As Boolean) As String
    Dim codes As Variant, labels As Variant, i As Long
    codes = Array("alive", "end_of_life", "hospitalized", "discharged", "deceased", "booked", "completed", "cancelled", "no_show")
    labels = Array("通常", "看取り", "入院中", "退所済み", "死亡", "予約済み", "実施済み", "取消", "来訪なし")
    For i = 0 To UBound(codes)
        If toLabel Then
            If s = codes(i) Then StatusText = labels(i): Exit Function
        Else
            If s = labels(i) Then StatusText = codes(i): Exit Function
        End If
    Next
    Err.Raise 5, , "Unknown status: " & s
End Function
Private Function StatusCol(ByVal n As Long, ByVal c As Long) As Boolean
    StatusCol = (n = 2 And c = 4) Or (n = 5 And c = 9)
End Function
Private Function PositiveInt(ByVal v As Variant) As Long
    If Not IsNumeric(v) Then Err.Raise 5, , "Integer required."
    If CDbl(v) < 1 Or CDbl(v) > 2147483646# Or CDbl(v) <> Fix(CDbl(v)) Then Err.Raise 5, , "Positive integer required."
    PositiveInt = CLng(v)
End Function
Private Function SafeString(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Err.Raise 5, , "Cell error."
    s = CStr(v)
    If InStr(s, vbCr) Or InStr(s, vbLf) Or InStr(s, vbTab) Then Err.Raise 5, , "Line breaks and tabs are not permitted."
    If Len(s) > 250 Then Err.Raise 5, , "Text too long."
    If Len(Trim$(s)) > 0 Then
        If InStr("=+-@", Left$(Trim$(s), 1)) > 0 Then Err.Raise 5, , "Formula-like input not permitted."
    End If
    SafeString = s
End Function
Private Function Decode(ByVal n As Long, ByVal c As Long, ByVal s As String) As Variant
    Dim x As Date, h As Long, m As Long
    If Len(s) = 0 Then Decode = Empty: Exit Function
    If DateCol(n, c) Then
        If Not s Like "####-##-##" Then Err.Raise 5, , "Date must be yyyy-mm-dd."
        x = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Right$(s, 2)))
        If Format$(x, "yyyy-mm-dd") <> s Then Err.Raise 5, , "Invalid date."
        Decode = CDbl(x)
    ElseIf TimeCol(n, c) Then
        If Not s Like "##:##" Then Err.Raise 5, , "Time must be hh:mm."
        h = CLng(Left$(s, 2)): m = CLng(Right$(s, 2))
        If h > 24 Or m > 59 Or (h = 24 And m > 0) Then Err.Raise 5, , "Invalid time."
        Decode = (h * 60 + m) / 1440#
    ElseIf IntCol(n, c) Then
        Decode = PositiveInt(s)
    ElseIf n = 4 And c = 2 And IsNumeric(s) Then
        Decode = CDbl(s)
    ElseIf StatusCol(n, c) Then
        Decode = StatusText(s, True)
    Else
        Decode = SafeString(s)
    End If
End Function
Private Function Encode(ByVal n As Long, ByVal c As Long, ByVal v As Variant) As String
    Dim mins As Long
    If IsError(v) Then Err.Raise 5, , "Cell error."
    If Len(CStr(v)) = 0 Then Exit Function
    If DateCol(n, c) Then
        If Not IsNumeric(v) Then Err.Raise 5, , "Enter an Excel date."
        If CDbl(v) <> Fix(CDbl(v)) Or CDbl(v) < 61 Then Err.Raise 5, , "Invalid date."
        Encode = Format$(CDate(v), "yyyy-mm-dd")
    ElseIf TimeCol(n, c) Then
        If Not IsNumeric(v) Then Err.Raise 5, , "Enter an Excel time."
        If CDbl(v) < 0 Or CDbl(v) > 1 Then Err.Raise 5, , "Invalid time."
        mins = CLng(CDbl(v) * 1440#)
        If Abs(CDbl(v) * 1440# - mins) > 0.000001 Then Err.Raise 5, , "Minute precision required."
        Encode = Format$(mins \ 60, "00") & ":" & Format$(mins Mod 60, "00")
    ElseIf IntCol(n, c) Then
        Encode = CStr(PositiveInt(v))
    ElseIf StatusCol(n, c) Then
        Encode = StatusText(CStr(v), False)
    Else
        Encode = SafeString(v)
    End If
End Function
Private Sub ValidateRow(ByVal n As Long, ByVal a As Variant)
    Dim s As String
    If n = 2 Then
        If Len(Trim$(a(2))) = 0 Or (a(3) <> "従来" And a(3) <> "ユニット") Then Err.Raise 5, , "Name or affiliation invalid."
        If InStr("|alive|end_of_life|hospitalized|discharged|deceased|", "|" & a(4) & "|") = 0 Then Err.Raise 5, , "Resident status invalid."
    ElseIf n = 3 Then
        If a(2) <> "" And a(3) <> "" Then Err.Raise 5, , "Supply date or weekday, not both."
        If a(3) <> "" And InStr("|MON|TUE|WED|THU|FRI|SAT|SUN|", "|" & a(3) & "|") = 0 Then Err.Raise 5, , "Invalid weekday."
        If a(4) = "" Or a(5) = "" Or a(4) >= a(5) Then Err.Raise 5, , "Time range invalid."
        If InStr("|ALL|従来|ユニット|", "|" & a(6) & "|") = 0 Then Err.Raise 5, , "Affiliation invalid."
        If InStr("|open|slot|closed|", "|" & a(7) & "|") = 0 Then Err.Raise 5, , "Rule type invalid."
        If a(7) = "slot" Then
            If a(6) = "ALL" Or a(8) = "" Then Err.Raise 5, , "slot requires explicit affiliation and positive capacity."
        ElseIf a(8) <> "" Then
            Err.Raise 5, , "Capacity applies to slot only."
        End If
    ElseIf n = 4 Then
        Select Case a(1)
            Case "min_gap_days"
                If Not IsNumeric(a(2)) Then Err.Raise 5, , "Gap invalid."
                If CDbl(a(2)) < 0 Or CDbl(a(2)) <> Fix(CDbl(a(2))) Then Err.Raise 5, , "Gap invalid."
            Case "max_future_bookings"
                Call PositiveInt(a(2))
            Case "gap_mode"
                If a(2) <> "clear_days" And a(2) <> "date_difference" Then Err.Raise 5, , "Gap mode invalid."
            Case Else
                Err.Raise 5, , "Unknown policy key."
        End Select
    ElseIf n = 5 Then
        If a(2) = "" Or a(3) = "" Or a(4) = "" Or a(5) = "" Or a(4) >= a(5) Or a(8) = "" Then Err.Raise 5, , "Incomplete reservation."
        If Application.CountIf(W(2).Range("A8:A507"), CDbl(a(2))) <> 1 Then Err.Raise 5, , "Unknown resident ID."
        If a(6) <> "従来" And a(6) <> "ユニット" Then Err.Raise 5, , "Invalid affiliation."
        If Len(Trim$(a(7))) = 0 Then Err.Raise 5, , "Relationship required."
        If InStr("|booked|completed|cancelled|no_show|", "|" & a(9) & "|") = 0 Then Err.Raise 5, , "Invalid reservation status."
    End If
End Sub
Private Function Canonical(ByVal n As Long) As String
    Dim x As Variant, a() As String, ids As Object, r As Long, c As Long, s As String, k As Variant
    Set ids = CreateObject("Scripting.Dictionary")
    x = W(n).Range(W(n).Cells(8, 1), W(n).Cells(LastRow(n), NCols(n))).Value2
    ReDim a(1 To NCols(n))
    s = Header(n) & vbCrLf
    For r = 1 To UBound(x, 1)
        If Application.CountA(W(n).Range(W(n).Cells(r + 7, 1), W(n).Cells(r + 7, NCols(n)))) > 0 Then
            For c = 1 To NCols(n)
                If W(n).Cells(r + 7, c).HasFormula Then Err.Raise 5, , "Formula in DB input."
                a(c) = Encode(n, c, x(r, c))
            Next
            If a(1) = "" Or ids.Exists(a(1)) Then Err.Raise 5, , "Missing or duplicate ID/key."
            ids.Add a(1), True
            ValidateRow n, a
            For c = 1 To NCols(n)
                If c > 1 Then s = s & ","
                s = s & QuoteCsv(a(c))
            Next
            s = s & vbCrLf
        End If
    Next
    If n = 4 And ids.Count <> 3 Then Err.Raise 5, , "Three policy keys required."
    Canonical = s
End Function
Private Sub ConfigurePolicyLists()
    On Error GoTo Finish
    Dim r As Long, key As String, reference As String
    W(4).Unprotect
    For r = 8 To 20
        key = CStr(W(4).Cells(r, 1).Value2)
        reference = ""
        Select Case key
            Case "min_gap_days": reference = "=$E$8:$E$38"
            Case "gap_mode": reference = "=$F$8:$F$9"
            Case "max_future_bookings": reference = "=$G$8:$G$17"
        End Select
        With W(4).Cells(r, 2).Validation
            .Delete
            If reference <> "" Then
                .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=reference
                .InCellDropdown = True
                .ShowError = (key = "gap_mode")
            End If
        End With
    Next
Finish:
    W(4).Protect UserInterfaceOnly:=True
End Sub
Private Sub ReadDb(ByVal n As Long)
    Dim lines As Variant, f As Variant, x() As Variant, i As Long, c As Long, r As Long
    lines = Split(Replace(ReadText(DbPath(n)), vbCrLf, vbLf), vbLf)
    If lines(0) <> Header(n) Then Err.Raise 5, , "Header mismatch: " & DbName(n)
    ReDim x(1 To LastRow(n) - 7, 1 To NCols(n))
    For i = 1 To UBound(lines)
        If lines(i) = "" And i = UBound(lines) Then Exit For
        f = ParseLine(CStr(lines(i)), NCols(n))
        r = r + 1
        If r > UBound(x, 1) Then Err.Raise 5, , "Row limit exceeded."
        For c = 1 To NCols(n)
            x(r, c) = Decode(n, c, f(c))
        Next
    Next
    W(n).Range(W(n).Cells(8, 1), W(n).Cells(LastRow(n), NCols(n))).Value2 = x
End Sub
Public Sub LoadAll()
    On Error GoTo Failed
    Dim n As Long, why As String
    loaded = False
    For n = 1 To 8
        W(n).Unprotect
        W(n).Protect UserInterfaceOnly:=True
    Next
    W(1).Range("B3").Value2 = "LOADING"
    W(1).Range("L4:N4").ClearContents
    W(8).Range("B5:E5,B14:E14").ClearContents
    W(1).Range("O4").Value2 = W(8).Range("B4").Value2
    ClearNext
    For n = 2 To 5
        ReadDb n
        snapshots(n) = Canonical(n)
    Next
    ConfigurePolicyLists
    W(1).Range("B3").Value2 = "READY"
    loaded = True
    Application.CalculateFull
    RefreshNext
    Exit Sub
Failed:
    why = Err.Description
    W(1).Range("B3").Value2 = "ERROR"
    MsgBox "CSV load failed: " & why, vbCritical
End Sub
Public Sub ReloadAll()
    If MsgBox("Discard unsaved data edits and reload?", vbYesNo) = vbYes Then LoadAll
End Sub
Private Sub SaveDb(ByVal n As Long)
    GuardWrite
    Dim s As String, p As String, tmp As String, old As String, folder As String
    s = Canonical(n): p = DbPath(n): tmp = p & ".tmp"
    folder = ThisWorkbook.Path & "\db\backup"
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    old = folder & "\" & DbName(n) & "." & Format$(Now, "yyyymmdd_hhnnss") & ".bak"
    If Len(Dir(old)) > 0 Then old = old & "." & CStr(CLng(Timer * 1000))
    FileCopy p, old
    WriteText tmp, s
    If ReadText(tmp) <> s Then Err.Raise 5, , "Temporary CSV verification failed."
    If MoveFileExW(StrPtr(tmp), StrPtr(p), 9) = 0 Then Err.Raise 5, , "Could not replace CSV."
    snapshots(n) = s
End Sub
Private Sub CheckSaved()
    Dim n As Long
    For n = 2 To 5
        If Canonical(n) <> snapshots(n) Then Err.Raise 5, , "Unsaved DB edit: " & DbName(n)
    Next
End Sub
Public Sub SaveCurrent()
    On Error GoTo Failed
    Dim n As Long
    n = CurrentSheetNumber()
    If n < 2 Or n > 4 Then Exit Sub
    SaveDb n
    RefreshNext
    MsgBox "DB saved.", vbInformation
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
Private Function NewRow(ByVal n As Long) As Long
    Dim r As Long
    For r = 8 To LastRow(n)
        If Application.CountA(W(n).Range(W(n).Cells(r, 1), W(n).Cells(r, NCols(n)))) = 0 Then NewRow = r: Exit Function
    Next
    Err.Raise 5, , "DB row limit reached."
End Function
Private Function NextId(ByVal n As Long) As Long
    NextId = PositiveInt(Application.Max(W(n).Range("A8:A" & LastRow(n))) + 1)
End Function
Public Sub AddCurrent()
    On Error GoTo Failed
    GuardWrite
    Dim n As Long, r As Long
    n = CurrentSheetNumber()
    If n <> 2 And n <> 3 Then Exit Sub
    r = NewRow(n)
    W(n).Cells(r, 1).Value2 = NextId(n)
    If n = 2 Then W(n).Cells(r, 4).Value2 = "通常"
    W(n).Cells(r, 2).Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
Private Sub GuardSelection()
    If Val(W(1).Range("D4").Value2) > 1 And W(8).Range("B5").Value2 <> W(1).Range("N4").Value2 Then Err.Raise 5, , "対象者の選択を確定してください。"
End Sub
Public Sub RegisterVisit()
    On Error GoTo Failed
    GuardWrite: CheckSaved
    Application.CalculateFull
    GuardSelection
    Dim result As String, r As Long, n As Long, why As String
    result = W(1).Range("B11").Value2
    If result <> "可能" And result <> "可能（看取り）" Then Err.Raise 5, , "Not available: " & result
    n = PositiveInt(W(1).Range("J10").Value2)
    If Application.CountIf(W(1).Range("T40:T51"), W(1).Range("H10").Value2) <> 1 Then Err.Raise 5, , "続柄をリストから選択してください。"
    If MsgBox("Register visit for " & W(1).Range("D6").Value2 & "?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    r = NewRow(5)
    W(5).Cells(r, 1).Value2 = NextId(5)
    W(5).Cells(r, 2).Value2 = W(1).Range("L6").Value2
    W(5).Cells(r, 3).Value2 = W(1).Range("B10").Value2
    W(5).Cells(r, 4).Value2 = W(1).Range("D10").Value2
    W(5).Cells(r, 5).Value2 = W(1).Range("F10").Value2
    W(5).Cells(r, 6).Value2 = W(1).Range("F6").Value2
    W(5).Cells(r, 7).Value2 = W(1).Range("H10").Value2
    W(5).Cells(r, 8).Value2 = n
    W(5).Cells(r, 9).Value2 = "予約済み"
    SaveDb 5
    RefreshNext
    MsgBox "Reserved.", vbInformation
    Exit Sub
Failed:
    why = Err.Description
    If r > 0 Then W(5).Range(W(5).Cells(r, 1), W(5).Cells(r, 9)).ClearContents
    MsgBox why, vbExclamation
End Sub
Public Sub UpdateVisitStatus()
    On Error GoTo Failed
    GuardWrite: CheckSaved
    Application.CalculateFull
    GuardSelection
    Dim id As Long, hit As Variant, r As Long, st As String, prev As String, why As String
    id = PositiveInt(W(1).Range("B13").Value2)
    hit = Application.Match(id, W(5).Range("A8:A3007"), 0)
    If IsError(hit) Then Err.Raise 5, , "Reservation not found."
    r = CLng(hit) + 7
    If W(5).Cells(r, 2).Value2 <> W(1).Range("L6").Value2 Then Err.Raise 5, , "Select matching resident."
    prev = W(5).Cells(r, 9).Value2
    If prev <> "予約済み" Then Err.Raise 5, , "Only booked reservations can change."
    st = W(1).Range("D13").Value2
    If st <> "取消" And st <> "実施済み" And st <> "来訪なし" Then Err.Raise 5, , "Invalid target status."
    If st <> "取消" And CDbl(W(5).Cells(r, 3).Value2) > CDbl(Date) Then Err.Raise 5, , "Future visit cannot be completed."
    If MsgBox("Update reservation " & id & "?", vbYesNo) <> vbYes Then Exit Sub
    W(5).Cells(r, 9).Value2 = st
    SaveDb 5
    W(8).Range("B14:E14").ClearContents
    RefreshNext
    MsgBox "Updated.", vbInformation
    Exit Sub
Failed:
    why = Err.Description
    If r > 0 And prev <> "" Then W(5).Cells(r, 9).Value2 = prev
    MsgBox why, vbExclamation
End Sub
Public Sub SelectSlot()
    Dim r As Long
    If ActiveSheet.Name <> W(8).Name Or ActiveCell.Row < 19 Or ActiveCell.Row > 218 Then MsgBox "選択日の時間枠の行をクリックしてください。": Exit Sub
    r = ActiveCell.Row + 21
    If Len(W(1).Cells(r, 1).Value2) = 0 Then Exit Sub
    W(8).Range("D10").Value2 = W(1).Cells(r, 2).Value2
    W(8).Range("F10").Value2 = W(1).Cells(r, 3).Value2
    W(8).Range("D10").Select
End Sub
Public Sub ShowGuide(): W(8).Activate: End Sub
Public Sub ShowAllCalendar()
    On Error GoTo Failed
    If loaded Then
        autoBusy = True
        W(1).Range("L4:O4").ClearContents
        W(8).Range("B4:D4,B5:E5,B14:E14,D10,F10,H10,J10").ClearContents
        ClearNext
        Application.CalculateFull
    End If
    autoBusy = False
    ShowCalendar
    Exit Sub
Failed:
    autoBusy = False
    MsgBox Err.Description, vbExclamation
End Sub
Public Sub ShowHome(): W(8).Activate: End Sub
Public Sub ShowPeople(): W(2).Activate: End Sub
Public Sub ShowSchedule(): W(3).Activate: End Sub
Public Sub ShowPolicy(): W(4).Activate: End Sub
Public Sub ShowVisits(): W(5).Activate: End Sub


Public Sub ShowCalendar(): W(6).Activate: End Sub
Public Sub ShowMonthlyList()
    W(7).Activate
    On Error Resume Next
    W(7).PageSetup.PrintArea = "$A$1:$H$" & (7 + CLng(W(6).Range("F3").Value2))
    On Error GoTo 0
End Sub

Private Sub ClearNext()
    W(1).Range("L5:N5,P5:R5").ClearContents
End Sub

Private Sub SetNext(ByVal message As String)
    W(1).Range("L5").Value2 = W(1).Range("L6").Value2
    W(1).Range("M5").Value2 = W(1).Range("B4").Value2
    W(1).Range("N5").Value2 = message
    Application.Calculate
End Sub

Public Sub SelectPerson()
    On Error GoTo Failed
    autoBusy = True
    If Not loaded Then Err.Raise 5, , "DBを読み込んでください。"
    ApplyCandidate
    autoBusy = False
    Exit Sub
Failed:
    autoBusy = False
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub ApplyCandidate()
    Dim choice As String, r As Long, found As Boolean
    Application.CalculateFull
    choice = W(8).Range("B5").Value2
    If choice <> W(1).Range("N4").Value2 Then W(8).Range("D10,F10,H10,J10").ClearContents
    W(1).Range("L4:M4").ClearContents
    W(1).Range("N4").Value2 = choice
    W(8).Range("B14:E14").ClearContents
    If choice <> "" Then
        For r = 17 To 36
            If StrComp(choice, CStr(W(8).Cells(r, 13).Value2), vbBinaryCompare) = 0 Then found = True: Exit For
        Next
        If Not found Then Err.Raise 5, , "氏名候補リストから選択してください。"
        If Not IsNumeric(W(1).Cells(r, 12).Value2) Or W(1).Cells(r, 12).Value2 = "" Then Err.Raise 5, , "氏名候補がありません。"
        W(1).Range("L4").Value2 = W(1).Cells(r, 12).Value2
        W(1).Range("M4").Value2 = W(8).Range("B4").Value2
    End If
    W(1).Range("O4").Value2 = W(8).Range("B4").Value2
    RefreshNext
End Sub

Public Sub NextAvailable()
    SearchNext True
End Sub

Public Sub HomeChanged()
    If autoBusy Or Not loaded Then Exit Sub
    On Error GoTo Finally
    autoBusy = True
    If W(8).Range("B4").Value2 <> W(1).Range("O4").Value2 Then
        W(1).Range("O4").Value2 = W(8).Range("B4").Value2
        W(1).Range("L4:N4").ClearContents
        W(8).Range("B5:E5,B14:E14,D10,F10,H10,J10").ClearContents
        RefreshNext
    ElseIf W(8).Range("B5").Value2 <> W(1).Range("N4").Value2 Then
        ApplyCandidate
    End If
Finally:
    autoBusy = False
End Sub

Private Sub RefreshNext()
    ClearNext
    Application.CalculateFull
    If W(1).Range("L6").Value2 <> "" Then SearchNext False
End Sub

Private Sub SearchNext(ByVal apply As Boolean)
    On Error GoTo Failed
    Dim originalDate As Variant, originalStart As Variant, originalEnd As Variant
    Dim d As Long, firstDay As Long, today As Long, r As Long
    Dim slots As Variant, start As Double, finish As Double, best As Double, why As String
    Dim saved As Boolean, found As Boolean
    ClearNext
    Application.CalculateFull
    If W(1).Range("L6").Value2 = "" Then Err.Raise 5, , "対象者を選択してください。"
    why = W(1).Range("L7").Value2
    If Len(why) > 0 Then SetNext why: Exit Sub
    originalDate = W(8).Range("B10").Formula
    originalStart = W(8).Range("D10").Formula
    originalEnd = W(8).Range("F10").Formula
    saved = True
    today = CLng(Date)
    firstDay = today
    If IsNumeric(W(1).Range("H7").Value2) Then
        If W(1).Range("H7").Value2 > firstDay Then firstDay = CLng(W(1).Range("H7").Value2)
    End If
    For d = firstDay To CLng(W(1).Range("U5").Value2) - 1
        W(8).Range("B10").Value2 = d
        Application.CalculateFull
        slots = W(1).Range("A40:F239").Value2
        best = 2
        For r = 1 To UBound(slots, 1)
            If slots(r, 5) = "可能" Then
                If CDbl(slots(r, 2)) < best Then
                    best = CDbl(slots(r, 2))
                    start = best: finish = CDbl(slots(r, 3))
                End If
            End If
        Next
        If best < 2 Then
            W(8).Range("D10").Value2 = start
            W(8).Range("F10").Value2 = finish
            Application.CalculateFull
            If W(1).Range("B11").Value2 = "可能" Then
                W(1).Range("P5").Value2 = d
                W(1).Range("Q5").Value2 = start
                W(1).Range("R5").Value2 = finish
                SetNext Format$(CDate(d), "yyyy-mm-dd") & " " & Format$(start, "hh:mm") & "～" & Format$(finish, "hh:mm")
                found = True
                GoTo Restore
            End If
        End If
    Next
    SetNext "1か月以内に予約可能枠なし"
Restore:
    If saved And (Not found Or Not apply) Then
        W(8).Range("B10").Formula = originalDate
        W(8).Range("D10").Formula = originalStart
        W(8).Range("F10").Formula = originalEnd
        Application.CalculateFull
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
    Resume Restore
End Sub
