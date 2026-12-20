Option Explicit
Option Compare Binary
#If VBA7 Then
Private Declare PtrSafe Function MoveFileExW Lib "kernel32" (ByVal src As LongPtr, ByVal dst As LongPtr, ByVal flags As Long) As Long
#Else
Private Declare Function MoveFileExW Lib "kernel32" (ByVal src As Long, ByVal dst As Long, ByVal flags As Long) As Long
#End If
Private snapshots(2 To 5) As String
Private loaded As Boolean
Private compactRequested As Boolean, compactApplied As Boolean
Private previousFullScreen As Boolean, fullScreenBarsSaved As Boolean
Private previousFormulaBar As Boolean, previousStatusBar As Boolean
Private autoBusy As Boolean
Private residentKeys(1 To 500) As String
Private residentLabels As Variant
Private labelIndex As Object
Private Const PickTime As Long = 0
Private Const PickRelation As Long = 1
Private Const PickCount As Long = 2
Private pending(0 To 2) As Variant
Private marked(0 To 2) As String
Private calendarNotesBusy As Boolean
Private todayTouched As Object
Private diskSnapshots(2 To 5) As String
Private lockDepth As Long
Private lastBackup As Date
Private backupPending As Boolean
Private backupScheduled As Date
' The value-only XLSX is rebuilt on save at most this often; load, close and the button always rebuild.
Private Const BackupIntervalMinutes As Long = 15
' CSV generations in db\backup: every copy from the last 90 days, then the newest per month.
Private Const GenerationDays As Long = 90
Private Const ConflictMessage As String = "DBが他で変更されました。再読込してください。"
Private Const ResidentAffiliation As Long = 5
Private Const ResidentStatus As Long = 6
' BEGIN RECEPTION
Private Const VisitDateCell As String = "B15"
Private Const SlotCell As String = "B16"
Private Const StartCell As String = "B17"
Private Const EndCell As String = "B18"
Private Const RelationCell As String = "B20"
Private Const VisitorsCell As String = "B21"
Private Const BookingCell As String = "B9"
Private Const ChangeIdCell As String = "X4"
' END RECEPTION

Private Function W(ByVal n As Long) As Worksheet
    Set W = ThisWorkbook.Worksheets(Choose(n, "氏名検索", "入居者管理", "日時管理", "制約設定", "予約管理", "月間カレンダー", "月間予約一覧", "受付", "本日の予定"))
End Function
' Excel dependencies stay clean between minute changes. The booking decision
' (B11) still reads NOW() and is recalculated immediately before registration.
Private Function UpdateClock() As Boolean
    Dim stamp As Date, oldTime As Date, engine As Worksheet, newDay As Boolean
    Set engine = W(1)
    stamp = Now
    oldTime = CDate(engine.Range("AZ2").Value2)
    If engine.Range("AZ1").Value2 <> Fix(CDbl(stamp)) Then
        engine.Range("AZ1").Value2 = Fix(CDbl(stamp))
        newDay = True
    End If
    If newDay Or DateDiff("n", oldTime, stamp) <> 0 Or (Second(oldTime) = 0) <> (Second(stamp) = 0) Then
        engine.Range("AZ2").Value2 = CDbl(stamp)
        UpdateClock = newDay
        If Not IsError(W(8).Range(VisitDateCell).Value2) Then
            If W(8).Range(VisitDateCell).Value2 = Fix(CDbl(stamp)) Then UpdateClock = True
        End If
    End If
End Function

Public Sub SyncVisitClock()
    If loaded Then Call UpdateClock()
End Sub

Private Function CurrentSheetNumber() As Long
    Dim n As Long
    For n = 1 To 9
        If ActiveSheet.Name = W(n).Name Then CurrentSheetNumber = n: Exit Function
    Next
End Function
Private Function DbName(ByVal n As Long) As String
    DbName = Choose(n - 1, "resident_master.csv", "visit_schedule.csv", "visit_policy.csv", "visit_reservations.csv")
End Function
Private Function Header(ByVal n As Long) As String
    Header = Choose(n - 1, "id,name,name_katakana,name_romaji,affiliation,status,room", "id,date,day_of_week,start_time,end_time,affiliation,rule_type,capacity,description", "key,value,description", "id,resident_id,name,date,start_time,end_time,affiliation_at_booking,relationship,visitors_count,status,changed_from_id,confirmed_at")
End Function
Private Function LastRow(ByVal n As Long) As Long
    LastRow = Choose(n - 1, 507, 207, 20, 3007)
End Function
Private Function NCols(ByVal n As Long) As Long
    NCols = Choose(n - 1, 7, 9, 3, 12)
End Function
Private Function DbPath(ByVal n As Long) As String
    If Len(ThisWorkbook.Path) = 0 Or InStr(ThisWorkbook.Path, "://") > 0 Then Err.Raise 5, , "ブックをローカルまたは共有フォルダーに置いてから開いてください。"
    DbPath = ThisWorkbook.Path & "\db\" & DbName(n)
End Function
Private Sub GuardWrite()
    If ThisWorkbook.ReadOnly Then Err.Raise 5, , "読み取り専用で開いているため、DBに保存できません。"
    If Not loaded Then Err.Raise 5, , "DBが読み込まれていません。「DB再読込」を押してください。"
End Sub
Private Function ReadText(ByVal p As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile p
    ReadText = st.ReadText
    st.Close
End Function
' A CSV saved by Excel as "CSV (comma)" is Shift-JIS: reading it as UTF-8 leaves U+FFFD.
' Stop there, before garbled names or relationships can be saved back.
Private Function ReadCsvText(ByVal n As Long) As String
    Dim s As String
    s = ReadText(DbPath(n))
    If InStr(s, ChrW(&HFFFD)) > 0 Then Err.Raise 5, , DbName(n) & " がUTF-8で保存されていないため読み込めません。Excelで直接開いて保存した可能性があります。db\backup の世代から戻すか、「CSV UTF-8」形式で保存し直してください。"
    ReadCsvText = s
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
            If j > count Then Err.Raise 5, , "CSVの列が多すぎます。"
            fin = False
        ElseIf fin Then
            Err.Raise 5, , "CSVの引用符が正しくありません。"
        ElseIf ch = """" Then
            If Len(f(j)) Then Err.Raise 5, , "CSVの引用符が正しくありません。"
            q = True
        Else
            f(j) = f(j) & ch
        End If
    Next
    If q Or j <> count Then Err.Raise 5, , "CSVの行の形式が正しくありません。"
    ParseLine = f
End Function
Private Function DateCol(ByVal n As Long, ByVal c As Long) As Boolean
    DateCol = (n = 3 And c = 2) Or (n = 5 And c = 4)
End Function
Private Function TimeCol(ByVal n As Long, ByVal c As Long) As Boolean
    TimeCol = (n = 3 And (c = 4 Or c = 5)) Or (n = 5 And (c = 5 Or c = 6))
End Function
Private Function IntCol(ByVal n As Long, ByVal c As Long) As Boolean
    IntCol = ((n = 2 Or n = 3) And c = 1) Or (n = 3 And c = 8) Or (n = 5 And (c = 2 Or c = 9))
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
    Err.Raise 5, , "不明な状態です: " & s
End Function
Private Function StatusCol(ByVal n As Long, ByVal c As Long) As Boolean
    StatusCol = (n = 2 And c = ResidentStatus) Or (n = 5 And c = 10)
End Function
Private Function PositiveInt(ByVal v As Variant) As Long
    If Not IsNumeric(v) Then Err.Raise 5, , "整数を入力してください。"
    If CDbl(v) < 1 Or CDbl(v) > 2147483646# Or CDbl(v) <> Fix(CDbl(v)) Then Err.Raise 5, , "1以上の整数を入力してください。"
    PositiveInt = CLng(v)
End Function
Private Function SafeString(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Err.Raise 5, , "セルにエラー値があります。"
    s = CStr(v)
    If InStr(s, vbCr) Or InStr(s, vbLf) Or InStr(s, vbTab) Then Err.Raise 5, , "改行やタブは使えません。"
    If Len(s) > 250 Then Err.Raise 5, , "文字数が多すぎます（250文字まで）。"
    If Len(Trim$(s)) > 0 Then
        If InStr("=+-@", Left$(Trim$(s), 1)) > 0 Then Err.Raise 5, , "先頭が = + - @ の入力は使えません。"
    End If
    SafeString = s
End Function
Private Function VisitId(ByVal value As Variant) As String
    If VarType(value) <> vbString Then Err.Raise 5, , "予約IDは文字列で入力してください。"
    If Len(value) <> 15 Or Not (value Like "############[a-z][a-z][A-Z]") Then Err.Raise 5, , "予約ID形式不正"
    VisitId = CStr(value)
End Function
Private Function VisitMinute(ByVal dayText As String, ByVal timeText As String) As String
    VisitMinute = Replace(dayText, "-", "") & Replace(timeText, ":", "")
End Function
Private Function NextVisitId(ByVal dayValue As Variant, ByVal timeValue As Variant, ByVal affiliation As String) As String
    Dim prefix As String, ident As String, values As Variant, i As Long, seq As Long, maximum As Long, codes As Object
    Set codes = PolicyAffiliationCodes()
    If Not codes.Exists(affiliation) Then Err.Raise 5, , "所属コードが設定されていません。"
    prefix = VisitMinute(Encode(5, 4, dayValue), Encode(5, 5, timeValue))
    maximum = -1
    values = W(5).Range("A8:A" & LastRow(5)).Value2
    For i = 1 To UBound(values, 1)
        If Left$(CStr(values(i, 1)), 12) = prefix Then
            ident = VisitId(values(i, 1))
            seq = 26 * (Asc(Mid$(ident, 13, 1)) - 97) + Asc(Mid$(ident, 14, 1)) - 97
            If seq > maximum Then maximum = seq
        End If
    Next
    seq = maximum + 1
    If seq >= 676 Then Err.Raise 5, , "同時刻の予約識別子が上限（zz）に達しました。"
    NextVisitId = prefix & Chr$(97 + seq \ 26) & Chr$(97 + seq Mod 26) & codes(affiliation)
End Function
Private Function Decode(ByVal n As Long, ByVal c As Long, ByVal s As String) As Variant
    Dim x As Date, h As Long, m As Long
    If Len(s) = 0 Then Decode = Empty: Exit Function
    If DateCol(n, c) Then
        If Not s Like "####-##-##" Then Err.Raise 5, , "日付は yyyy-mm-dd の形式にしてください。"
        x = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 6, 2)), CInt(Right$(s, 2)))
        If Format$(x, "yyyy-mm-dd") <> s Then Err.Raise 5, , "日付が正しくありません。"
        Decode = CDbl(x)
    ElseIf TimeCol(n, c) Then
        If Not s Like "##:##" Then Err.Raise 5, , "時刻は hh:mm の形式にしてください。"
        h = CLng(Left$(s, 2)): m = CLng(Right$(s, 2))
        If h > 24 Or m > 59 Or (h = 24 And m > 0) Then Err.Raise 5, , "時刻が正しくありません。"
        Decode = (h * 60 + m) / 1440#
    ElseIf n = 5 And (c = 1 Or c = 11) Then
        Decode = VisitId(s)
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
    If IsError(v) Then Err.Raise 5, , "セルにエラー値があります。"
    If Len(CStr(v)) = 0 Then Exit Function
    If DateCol(n, c) Then
        If Not IsNumeric(v) Then Err.Raise 5, , "日付を入力してください。"
        If CDbl(v) <> Fix(CDbl(v)) Or CDbl(v) < 61 Then Err.Raise 5, , "日付が正しくありません。"
        Encode = Format$(CDate(v), "yyyy-mm-dd")
    ElseIf TimeCol(n, c) Then
        If Not IsNumeric(v) Then Err.Raise 5, , "時刻を入力してください。"
        If CDbl(v) < 0 Or CDbl(v) > 1 Then Err.Raise 5, , "時刻が正しくありません。"
        mins = CLng(CDbl(v) * 1440#)
        If Abs(CDbl(v) * 1440# - mins) > 0.000001 Then Err.Raise 5, , "時刻は分単位で入力してください。"
        Encode = Format$(mins \ 60, "00") & ":" & Format$(mins Mod 60, "00")
    ElseIf n = 5 And (c = 1 Or c = 11) Then
        Encode = VisitId(v)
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
        If Len(Trim$(a(2))) = 0 Then Err.Raise 5, , "入居者の氏名を入力してください。"
        If Not IsAffiliation(a(ResidentAffiliation)) Then Err.Raise 5, , "入居者の所属「" & a(ResidentAffiliation) & "」が制約設定の所属（affiliations）にありません。"
        If InStr("|alive|end_of_life|hospitalized|discharged|deceased|", "|" & a(ResidentStatus) & "|") = 0 Then Err.Raise 5, , "入居者の状態が正しくありません。"
    ElseIf n = 3 Then
        If a(2) <> "" And a(3) <> "" Then Err.Raise 5, , "日時管理では日付と曜日のどちらか一方だけを入力してください。"
        If a(3) <> "" And InStr("|MON|TUE|WED|THU|FRI|SAT|SUN|", "|" & a(3) & "|") = 0 Then Err.Raise 5, , "曜日は MON～SUN で入力してください。"
        If a(4) = "" Or a(5) = "" Or a(4) >= a(5) Then Err.Raise 5, , "開始・終了時刻を確認してください（終了は開始より後）。"
        If a(6) <> "ALL" And Not IsAffiliation(a(6)) Then Err.Raise 5, , "日時管理の所属「" & a(6) & "」が制約設定の所属（affiliations）にありません。"
        If InStr("|open|slot|closed|capacity|", "|" & a(7) & "|") = 0 Then Err.Raise 5, , "区分は open / slot / closed / capacity から選んでください。"
        If a(7) = "slot" Then
            If a(6) = "ALL" Or a(8) = "" Then Err.Raise 5, , "slot には所属（ALL以外）と組数を入力してください。"
        ElseIf a(7) = "capacity" Then
            If a(6) <> "ALL" Or a(8) = "" Then Err.Raise 5, , "capacity には ALL と組数を入力してください。"
        ElseIf a(8) <> "" Then
            Err.Raise 5, , "組数は slot / capacity の行だけに入力します。"
        End If
    ElseIf n = 4 Then
        Select Case a(1)
            Case "min_gap_days"
                If Not IsNumeric(a(2)) Then Err.Raise 5, , "面会間隔は0以上の整数にしてください。"
                If CDbl(a(2)) < 0 Or CDbl(a(2)) <> Fix(CDbl(a(2))) Then Err.Raise 5, , "面会間隔は0以上の整数にしてください。"
            Case "max_future_bookings"
                Call PositiveInt(a(2))
            Case "relationship_options"
                Call RelationshipChoices(CStr(a(2)))
            Case "affiliations"
                Call AffiliationChoices(CStr(a(2)))
            Case "affiliation_codes"
                Call ParseAffiliationCodes(CStr(a(2)))
            Case "max_visitors"
                If PositiveInt(a(2)) > 32767 Then Err.Raise 5, , "人数上限がリストの表示可能件数を超えています。"
            Case "booking_horizon_days"
                If a(2) <> "" Then
                    If Not IsNumeric(a(2)) Then Err.Raise 5, , "予約可能日数不正"
                    If CDbl(a(2)) < 0 Or CDbl(a(2)) > 2958465 Or CDbl(a(2)) <> Fix(CDbl(a(2))) Then Err.Raise 5, , "予約可能日数不正"
                End If
            Case "booking_end_date"
                If a(2) <> "" Then
                    Dim parsedDate As Variant
                    parsedDate = Decode(5, 4, a(2))
                End If
            Case "end_of_life_ignore_capacity"
                If a(2) <> "true" And a(2) <> "false" Then Err.Raise 5, , "visit_policy.csv の end_of_life_ignore_capacity は true または false を指定してください。"
            Case "max_choice_buttons"
                If PositiveInt(a(2)) > 12 Then Err.Raise 5, , "選択ボタン数は1～12"
            Case "max_time_slot_buttons"
                If PositiveInt(a(2)) > 24 Then Err.Raise 5, , "時間枠ボタン数は1～24"
            Case "gap_mode"
                If a(2) <> "clear_days" And a(2) <> "date_difference" Then Err.Raise 5, , "間隔の数え方は clear_days か date_difference です。"
            Case Else
                Err.Raise 5, , "制約設定に不明なキーがあります。"
        End Select
    ElseIf n = 5 Then
        If a(2) = "" Or a(3) = "" Or a(4) = "" Or a(5) = "" Or a(6) = "" Or a(5) >= a(6) Or a(9) = "" Then Err.Raise 5, , "予約データに不足があります。"
        If Application.CountIf(W(2).Range("A8:A507"), CDbl(a(2))) <> 1 Then Err.Raise 5, , "予約の入居者IDが入居者管理にありません。"
        If Left$(a(1), 12) <> VisitMinute(a(4), a(5)) Then Err.Raise 5, , "予約IDの日時不一致"
        If a(11) = a(1) Then Err.Raise 5, , "変更元IDが自身を参照しています"
        If Len(Trim$(a(7))) = 0 Then Err.Raise 5, , "予約時の所属が空欄です。"
        If Len(Trim$(a(8))) = 0 Then Err.Raise 5, , "続柄を入力してください。"
        If InStr("|booked|completed|cancelled|no_show|", "|" & a(10) & "|") = 0 Then Err.Raise 5, , "予約の状態が正しくありません。"
    End If
End Sub
Private Function Canonical(ByVal n As Long) As String
    Dim x As Variant, a() As String, ids As Object, sequences As Object, codeMap As Object, r As Long, c As Long, lines() As String, used As Long, k As Variant
    Dim capRules As Collection, capRule As Variant
    Set capRules = New Collection
    Set ids = CreateObject("Scripting.Dictionary")
    Set sequences = CreateObject("Scripting.Dictionary")
    Dim dbRange As Range, formulas As Variant, populated As Boolean
    Set dbRange = W(n).Range(W(n).Cells(8, 1), W(n).Cells(LastRow(n), NCols(n)))
    ' HasFormula is Null for a mix of formulas and constants.
    formulas = dbRange.HasFormula
    If IsNull(formulas) Or formulas Then Err.Raise 5, , "DBの入力欄に数式は使えません。"
    x = dbRange.Value2
    ReDim lines(0 To UBound(x, 1) + 1)
    ReDim a(1 To NCols(n))
    lines(0) = Header(n)
    For r = 1 To UBound(x, 1)
        populated = False
        For c = 1 To UBound(x, 2)
            If Not IsEmpty(x(r, c)) Then
                populated = True
                Exit For
            End If
        Next
        If populated Then
            For c = 1 To UBound(x, 2)
                If n = 4 And c = 2 And x(r, 1) = "booking_end_date" Then
                    a(c) = Encode(5, 4, x(r, c))
                ElseIf n = 4 And c = 2 And x(r, 1) = "end_of_life_ignore_capacity" Then
                    ' Excel can return Boolean even when the CSV supplied lowercase text.
                    If VarType(x(r, c)) = vbBoolean Then
                        a(c) = IIf(x(r, c), "true", "false")
                    Else
                        a(c) = LCase$(SafeString(x(r, c)))
                    End If
                Else
                    a(c) = Encode(n, c, x(r, c))
                End If
            Next
            If a(1) = "" Or ids.Exists(a(1)) Then Err.Raise 5, , "IDまたはキーが空欄か重複しています。"
            ids.Add a(1), True
            ValidateRow n, a
            If n = 3 Then
                If a(7) = "capacity" Then
                    For Each capRule In capRules
                        If capRule(0) = a(2) And capRule(1) = a(3) And capRule(2) < a(5) And a(4) < capRule(3) Then Err.Raise 5, , "共通定員の同一優先順位で時間帯が重複しています"
                    Next
                    capRules.Add Array(a(2), a(3), a(4), a(5))
                End If
            End If
            If n = 5 Then
                If sequences.Exists(Left$(a(1), 14)) Then Err.Raise 5, , "同時刻の予約識別子重複"
                sequences.Add Left$(a(1), 14), True
            End If
            For c = 1 To UBound(x, 2)
                a(c) = QuoteCsv(a(c))
            Next
            used = used + 1
            lines(used) = Join(a, ",")
        End If
    Next
    If n = 4 And ids.Count - IIf(ids.Exists("affiliations"), 1, 0) - IIf(ids.Exists("affiliation_codes"), 1, 0) - IIf(ids.Exists("end_of_life_ignore_capacity"), 1, 0) - IIf(ids.Exists("max_choice_buttons"), 1, 0) - IIf(ids.Exists("max_time_slot_buttons"), 1, 0) <> 7 Then Err.Raise 5, , "visit_policy.csv の設定は7件必要です。sample_data の設定キーと照合してください。"
    If n = 4 Then Set codeMap = PolicyAffiliationCodes()
    ReDim Preserve lines(0 To used + 1)
    Canonical = Join(lines, vbCrLf)
End Function
Private Function ChoiceList(ByVal raw As String, ByVal label As String) As Variant
    Dim choices As Variant, optionName As Variant, seen As Object, item As String
    Set seen = CreateObject("Scripting.Dictionary")
    If Len(raw) = 0 Then Err.Raise 5, , label & "を設定してください。"
    choices = Split(raw, "|")
    For Each optionName In choices
        item = SafeString(optionName)
        If item = "" Or item <> Trim$(item) Or Left$(item, 1) = "　" Or Right$(item, 1) = "　" Then Err.Raise 5, , label & "は前後の空白や空の項目を除き、半角 | で区切ってください。"
        If seen.Exists(item) Then Err.Raise 5, , label & "の選択肢が重複しています。"
        seen.Add item, True
    Next
    ChoiceList = choices
End Function
Private Function RelationshipChoices(ByVal raw As String) As Variant
    RelationshipChoices = ChoiceList(raw, "続柄")
End Function
Private Function AffiliationChoices(ByVal raw As String) As Variant
    Dim choices As Variant, i As Long
    choices = ChoiceList(raw, "所属")
    For i = 0 To UBound(choices)
        If choices(i) = "ALL" Then Err.Raise 5, , "所属に ALL は使えません（日時管理で全所属を表す予約語です）。"
    Next
    AffiliationChoices = choices
End Function
' Affiliations from the policy sheet; the original two units when the key is absent.
Private Function Affiliations() As Variant
    Dim hit As Variant
    hit = Application.Match("affiliations", W(4).Range("A8:A20"), 0)
    If IsError(hit) Then
        Affiliations = Array("従来", "ユニット")
    Else
        Affiliations = AffiliationChoices(CStr(W(4).Cells(CLng(hit) + 7, 2).Value2))
    End If
End Function
Private Function ParseAffiliationCodes(ByVal raw As String) As Object
    Dim result As Object, used As Object, item As Variant, i As Long, label As String, code As String
    Set result = CreateObject("Scripting.Dictionary")
    Set used = CreateObject("Scripting.Dictionary")
    For Each item In ChoiceList(raw, "所属コード")
        i = InStrRev(item, ":")
        If i < 2 Then Err.Raise 5, , "所属コードは 所属名:大文字1字 の形式にしてください。"
        label = Left$(item, i - 1): code = Mid$(item, i + 1)
        If label <> Trim$(label) Or Left$(label, 1) = "　" Or Right$(label, 1) = "　" Or Not (code Like "[A-Z]") Then Err.Raise 5, , "所属コード形式不正"
        If result.Exists(label) Or used.Exists(code) Then Err.Raise 5, , "所属コードが重複しています。"
        result.Add label, code: used.Add code, True
    Next
    Set ParseAffiliationCodes = result
End Function
Private Function PolicyAffiliationCodes() As Object
    Dim hit As Variant, result As Object, item As Variant
    hit = Application.Match("affiliation_codes", W(4).Range("A8:A20"), 0)
    If IsError(hit) Then
        Set result = ParseAffiliationCodes("従来:M|ユニット:U")
    Else
        Set result = ParseAffiliationCodes(CStr(W(4).Cells(CLng(hit) + 7, 2).Value2))
    End If
    For Each item In Affiliations()
        If Not result.Exists(item) Then Err.Raise 5, , "すべての所属に affiliation_codes を設定してください。"
    Next
    Set PolicyAffiliationCodes = result
End Function
Private Function IsAffiliation(ByVal value As String) As Boolean
    Dim item As Variant
    For Each item In Affiliations()
        If CStr(item) = value Then IsAffiliation = True: Exit Function
    Next
End Function
Private Sub ConfigureAffiliationLists()
    Dim choices As Variant, reason As String
    choices = Affiliations()
    On Error GoTo Failed
    W(2).Unprotect
    W(3).Unprotect
    SetListValidation W(2).Range("E8:E507"), Join(choices, ",")
    SetListValidation W(3).Range("F8:F207"), "ALL," & Join(choices, ",")
    W(2).Protect UserInterfaceOnly:=True
    W(3).Protect UserInterfaceOnly:=True
    Exit Sub
Failed:
    reason = Err.Description
    W(2).Protect UserInterfaceOnly:=True
    W(3).Protect UserInterfaceOnly:=True
    Err.Raise 5, , reason
End Sub
Private Sub SetListValidation(ByVal target As Range, ByVal items As String)
    With target.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=items
        .InCellDropdown = True
        .ShowError = True
        .ErrorMessage = "制約設定の所属（affiliations）から選んでください。"
    End With
End Sub

Private Function PolicySetting(ByVal key As String) As Variant
    Dim hit As Variant
    hit = Application.Match(key, W(4).Range("A8:A20"), 0)
    If IsError(hit) Then Err.Raise 5, , "制約設定に " & key & " がありません。"
    PolicySetting = W(4).Cells(CLng(hit) + 7, 2).Value2
End Function

Private Sub InstallReceptionList(ByVal address As String, ByVal source As Range, Optional ByVal strict As Boolean = True)
    With W(8).Range(address).MergeArea.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & source.Address
        .InCellDropdown = True
        .ShowError = strict
        .ErrorMessage = "現在のリストから選んでください。"
    End With
End Sub

Private Sub ConfigureVisitorLists()
    Dim choices As Variant, limit As Long, i As Long, numbers() As Variant, reason As String
    choices = RelationshipChoices(CStr(PolicySetting("relationship_options")))
    limit = PositiveInt(PolicySetting("max_visitors"))
    On Error GoTo Failed
    W(8).Unprotect
    W(8).Range("T40:U32806").ClearContents
    W(8).Range(RelationCell).MergeArea.NumberFormat = "@"
    W(8).Range("T40").Resize(UBound(choices) + 1, 1).NumberFormat = "@"
    For i = 0 To UBound(choices)
        W(8).Cells(40 + i, 20).Value2 = choices(i)
    Next
    ReDim numbers(1 To limit, 1 To 1)
    For i = 1 To limit
        numbers(i, 1) = i
    Next
    W(8).Range("U40").Resize(limit, 1).Value2 = numbers
    InstallReceptionList RelationCell, W(8).Range("T40").Resize(UBound(choices) + 1, 1)
    InstallReceptionList VisitorsCell, W(8).Range("U40").Resize(limit, 1)
    W(8).Protect UserInterfaceOnly:=True
    Exit Sub
Failed:
    reason = Err.Description
    W(8).Protect UserInterfaceOnly:=True
    Err.Raise 5, , reason
End Sub

Private Function PolicyFormat(ByVal key As String) As String
    Select Case key
        Case "booking_end_date": PolicyFormat = "yyyy-mm-dd"
        Case "end_of_life_ignore_capacity", "gap_mode", "relationship_options", "affiliations", "affiliation_codes": PolicyFormat = "@"
        Case Else: PolicyFormat = "General"
    End Select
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
        W(4).Cells(r, 2).NumberFormat = PolicyFormat(key)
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
    lines = Split(Replace(ReadCsvText(n), vbCrLf, vbLf), vbLf)
    If lines(0) <> Header(n) Then Err.Raise 5, , "CSVの見出し（列名・列順）が違います: " & DbName(n)
    ReDim x(1 To LastRow(n) - 7, 1 To NCols(n))
    For i = 1 To UBound(lines)
        If lines(i) = "" And i = UBound(lines) Then Exit For
        f = ParseLine(CStr(lines(i)), NCols(n))
        r = r + 1
        If r > UBound(x, 1) Then Err.Raise 5, , "行数の上限を超えています。"
        If n = 4 Then W(n).Cells(r + 7, 2).NumberFormat = PolicyFormat(CStr(f(1)))
        For c = 1 To NCols(n)
            If n = 4 And c = 2 And f(1) = "booking_end_date" Then
                x(r, c) = Decode(5, 4, f(c))
            ElseIf n = 4 And c = 2 And f(1) = "end_of_life_ignore_capacity" Then
                x(r, c) = LCase$(SafeString(f(c)))
            ElseIf n = 4 And c = 2 And PolicyFormat(CStr(f(1))) = "@" Then
                x(r, c) = SafeString(f(c))
            Else
                x(r, c) = Decode(n, c, f(c))
            End If
        Next
    Next
    W(n).Range(W(n).Cells(8, 1), W(n).Cells(LastRow(n), NCols(n))).Value2 = x
End Sub
' Native Excel APIs handle Office enums, Single coordinates and FormulaArray.
Private Sub PrepareExcelSheet(ByVal n As Long)
    Dim sh As Worksheet, col As Long, span As Range, expression As String, hint As Shape
    Set sh = W(n)
    If n = 1 Then
        For col = 38 To 45 ' AL:AS, one start/end histogram per column
            Set span = sh.Cells(8, col).Resize(1441, 1)
            expression = "=" & CStr(sh.Cells(5, col).Value2)
            If Left$(expression, 11) <> "=FREQUENCY(" Then Err.Raise 5, , "定員計算の配列数式がありません。"
            If Not span.Cells(1, 1).HasArray Then span.FormulaArray = expression
            If span.Cells(1, 1).CurrentArray.Address <> span.Address Then Err.Raise 5, , "定員計算の範囲が不正です。"
        Next
    ElseIf n = 8 Then
        On Error Resume Next
        Set hint = sh.Shapes("DraftHint")
        On Error GoTo 0
        If hint Is Nothing Then
            Set hint = sh.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, 100, 28)
            hint.Name = "DraftHint"
            hint.Placement = xlFreeFloating
            hint.Line.Visible = msoFalse
            hint.Fill.Solid
            hint.Fill.ForeColor.RGB = vbWhite
            hint.TextFrame.HorizontalAlignment = xlHAlignCenter
            hint.TextFrame.VerticalAlignment = xlVAlignCenter
            hint.TextFrame.Characters.Text = "選択してください"
            hint.TextFrame.Characters.Font.Size = 10
        End If
        hint.Visible = msoFalse
    End If
End Sub

Public Sub LoadAll()
    On Error GoTo Failed
    Dim n As Long, why As String
    Dim priorMode As XlCalculation, suspended As Boolean
    loaded = False
    priorMode = Application.Calculation
    If priorMode <> xlCalculationManual Then
        Application.Calculation = xlCalculationManual
        suspended = True
    End If
    Set todayTouched = CreateObject("Scripting.Dictionary")
    AcquireDbLock
    For n = 1 To 9
        W(n).Unprotect
        PrepareExcelSheet n
        W(n).Protect UserInterfaceOnly:=True
    Next
    W(6).Range("B3").Formula = "='氏名検索'!$AZ$1"
    Call UpdateClock()
    W(1).Range("B3").Value2 = "LOADING"
    W(1).Range("L4:N4").ClearContents
    W(8).Range("B4:F4,B9:F9").ClearContents
    ClearDraft
    W(8).Range("B15:F15").ClearContents
    W(1).Range("O4").ClearContents
    ClearNext
    For n = 2 To 5
        ReadDb n
        diskSnapshots(n) = ReadText(DbPath(n))
    Next
    ' Validate after every sheet is filled: residents and times check the policy's affiliations.
    For n = 2 To 5
        snapshots(n) = Canonical(n)
    Next
    ConfigurePolicyLists
    ConfigureVisitorLists
    ConfigureAffiliationLists
    RebuildResidentIndex
    FilterResidents
    W(1).Range("B3").Value2 = "READY"
    loaded = True
    ReleaseDbLock
    ClearChange
    If suspended Then Application.Calculation = priorMode
    suspended = False
    RefreshNext
    BackupNow
    RefreshCalendarNotes
    Exit Sub
Failed:
    why = Err.Description
    ReleaseDbLock
    loaded = False
    On Error Resume Next
    If n >= 1 And n <= 9 Then W(n).Protect UserInterfaceOnly:=True
    If suspended Then Application.Calculation = priorMode
    W(1).Range("B3").Value2 = "ERROR"
    RefreshUI
    On Error GoTo 0
    MsgBox "DBを読み込めませんでした: " & why, vbCritical
End Sub
Public Sub ReloadAll()
    If MsgBox("保存していない編集を破棄して、DBを読み込み直しますか？", vbYesNo) = vbYes Then LoadAll
End Sub
Private Sub SaveDb(ByVal n As Long)
    Dim reason As String, j As Long
    GuardWrite
    AcquireDbLock
    On Error GoTo Failed
    For j = 2 To 5
        If ReadText(DbPath(j)) <> diskSnapshots(j) Then Err.Raise 5, , ConflictMessage
    Next
    SaveDbLocked n
    diskSnapshots(n) = snapshots(n)
    BackupIfStale
    RefreshCalendarNotes
    ReleaseDbLock
    Exit Sub
Failed:
    reason = Err.Description
    ReleaseDbLock
    Err.Raise 5, , reason
End Sub
Private Sub SaveDbLocked(ByVal n As Long)
    GuardWrite
    Dim s As String, p As String, tmp As String, old As String, folder As String
    s = Canonical(n): p = DbPath(n): tmp = p & ".tmp"
    folder = ThisWorkbook.Path & "\db\backup"
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    old = folder & "\" & DbName(n) & "." & Format$(Now, "yyyymmdd_hhnnss") & ".bak"
    If Len(Dir(old)) > 0 Then old = old & "." & CStr(CLng(Timer * 1000))
    FileCopy p, old
    PruneGenerations folder, DbName(n)
    WriteText tmp, s
    If ReadText(tmp) <> s Then Err.Raise 5, , "一時CSVの確認に失敗しました。保存は行っていません。"
    If MoveFileExW(StrPtr(tmp), StrPtr(p), 9) = 0 Then Err.Raise 5, , "CSVを置き換えられませんでした。保存は行っていません。"
    snapshots(n) = s
End Sub
Private Sub CheckSaved()
    Dim n As Long
    For n = 2 To 5
        If Canonical(n) <> snapshots(n) Then Err.Raise 5, , "保存していないDBの編集があります: " & DbName(n)
    Next
End Sub
Public Sub SaveCurrent()
    On Error GoTo Failed
    Dim n As Long
    n = CurrentSheetNumber()
    If n < 2 Or n > 4 Then Exit Sub
    If n = 2 Then
        Dim i As Long
        For i = 8 To LastRow(5)
            If W(5).Cells(i, 1).Value2 <> "" Then
                If Application.CountIf(W(2).Range("A8:A507"), W(5).Cells(i, 2).Value2) <> 1 Then Err.Raise 5, , "予約履歴のある入居者IDを削除できません。"
            End If
        Next
    End If
    If n = 4 Then
        ' Existing residents and time rules must still use a listed affiliation.
        Call Canonical(2)
        Call Canonical(3)
    End If
    If Not WarnSettings(n) Then Exit Sub
    SaveDb n
    If n = 4 Then ConfigureVisitorLists
    If n = 4 Then ConfigureAffiliationLists
    If n = 2 Then
        autoBusy = True
        W(8).Range("B4:F4").ClearContents
        RebuildResidentIndex
        ResetNameInput
        autoBusy = False
    Else
        RefreshNext
    End If
    MsgBox "DBに保存しました。", vbInformation
    Exit Sub
Failed:
    autoBusy = False
    If Err.Description = ConflictMessage Then
        MsgBox ConflictMessage & vbCrLf & "編集中のシートは保存されていません。内容を控えてから「DB再読込」を押してください。", vbExclamation
    Else
        MsgBox Err.Description, vbExclamation
    End If
End Sub
Private Function NewRow(ByVal n As Long) As Long
    Dim r As Long
    For r = 8 To LastRow(n)
        If Application.CountA(W(n).Range(W(n).Cells(r, 1), W(n).Cells(r, NCols(n)))) = 0 Then NewRow = r: Exit Function
    Next
    Err.Raise 5, , "行数の上限に達しました。管理者へ連絡してください。"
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
    If n = 2 Then W(n).Cells(r, ResidentStatus).Value2 = "通常"
    W(n).Cells(r, 2).Select
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
Private Sub GuardSelection()
    If W(8).Range("B4").Value2 <> W(1).Range("O4").Value2 Then Err.Raise 5, , "氏名欄を再入力してください。"
    If W(1).Range("L6").Value2 = "" Then Err.Raise 5, , "氏名欄から対象者を選択してください。"
End Sub
Public Sub RegisterVisit()
    On Error GoTo Failed
    GuardWrite: CheckSaved
    FlushChoices
    SyncVisitClock
    Application.Calculate
    GuardSelection
    If W(8).Range("V10").Value2 <> 1 Then
        RefreshUI
        MsgBox "予約条件が変わりました。受付の表示を確認し、選び直してください。", vbExclamation
        Exit Sub
    End If
    Dim result As String, r As Long, n As Long, why As String, changeId As String, oldRow As Long, hit As Variant
    result = W(1).Range("B11").Value2
    If result <> "可能" And result <> "可能（看取り）" Then Err.Raise 5, , "予約できません: " & result
    n = PositiveInt(W(1).Range("J10").Value2)
    Dim relation As String, limit As Long
    limit = PositiveInt(PolicySetting("max_visitors"))
    If n > limit Then Err.Raise 5, , "人数は1～" & limit & "名までです。"
    relation = CStr(W(1).Range("H10").Value2)
    If relation = "" Or InStr(relation, "|") > 0 Or InStr(1, "|" & PolicySetting("relationship_options") & "|", "|" & relation & "|", vbBinaryCompare) = 0 Then Err.Raise 5, , "現在の選択肢から続柄を選んでください。"
    If MsgBox(W(8).Range("X6").Value2 & vbCrLf & W(1).Range("D6").Value2 & " " & Format(W(1).Range("B10"), "yyyy/mm/dd") & " " & Format(W(1).Range("D10"), "hh:mm") & "～" & Format(W(1).Range("F10"), "hh:mm") & " " & W(1).Range("H10") & " " & n & "名を確定しますか？", vbYesNo + vbQuestion + vbDefaultButton2) <> vbYes Then Exit Sub
    changeId = CStr(W(8).Range(ChangeIdCell).Value2)
    If Len(changeId) > 0 Then
        hit = Application.Match(changeId, W(5).Range("A8:A" & LastRow(5)), 0)
        If IsError(hit) Then Err.Raise 5, , "変更元予約不明"
        Dim candidateRow As Long
        candidateRow = CLng(hit) + 7
        If W(5).Cells(candidateRow, 2).Value2 <> W(1).Range("L6").Value2 Or W(5).Cells(candidateRow, 10).Value2 <> "予約済み" Or W(5).Cells(candidateRow, 4).Value2 < CDbl(Date) Then Err.Raise 5, , "変更元予約が無効"
        oldRow = candidateRow
        W(5).Cells(oldRow, 10).Value2 = "取消"
    End If
    r = NewRow(5)
    W(5).Cells(r, 1).Value2 = NextVisitId(W(1).Range("B10").Value2, W(1).Range("D10").Value2, W(1).Range("F6").Value2)
    W(5).Cells(r, 2).Value2 = W(1).Range("L6").Value2
    W(5).Cells(r, 3).Value2 = W(1).Range("D6").Value2
    W(5).Cells(r, 4).Value2 = W(1).Range("B10").Value2
    W(5).Cells(r, 5).Value2 = W(1).Range("D10").Value2
    W(5).Cells(r, 6).Value2 = W(1).Range("F10").Value2
    W(5).Cells(r, 7).Value2 = W(1).Range("F6").Value2
    W(5).Cells(r, 8).Value2 = W(1).Range("H10").Value2
    W(5).Cells(r, 9).Value2 = n
    W(5).Cells(r, 10).Value2 = "予約済み"
    If Len(changeId) > 0 Then W(5).Cells(r, 11).Value2 = changeId
    SaveDb 5
    oldRow = 0
    r = 0
    autoBusy = True
    ClearChange
    W(8).Range("B9:F9").ClearContents
    ClearDraft
    RefreshNext
    autoBusy = False
    MsgBox IIf(Len(changeId) > 0, "予約変更完了", "予約登録完了"), vbInformation
    Exit Sub
Failed:
    why = Err.Description
    autoBusy = False
    If r > 0 Then W(5).Range(W(5).Cells(r, 1), W(5).Cells(r, 12)).ClearContents
    If oldRow > 0 Then W(5).Cells(oldRow, 10).Value2 = "予約済み"
    If why = ConflictMessage Then
        OfferReloadAfterConflict
    Else
        MsgBox why, vbExclamation
    End If
End Sub
Private Function ChangeVisitStatus(ByVal rid As String, ByVal target As String, ByVal expectedResident As Long, ByVal correction As Boolean) As Boolean
    Dim hit As Variant, r As Long, prev As String, why As String, changed As Boolean
    On Error GoTo Failed
    hit = Application.Match(rid, W(5).Range("A8:A" & LastRow(5)), 0)
    If IsError(hit) Then Err.Raise 5, , "予約ID不明"
    r = CLng(hit) + 7
    If expectedResident > 0 And W(5).Cells(r, 2).Value2 <> expectedResident Then Err.Raise 5, , "対象者を確認してください。"
    prev = W(5).Cells(r, 10).Value2
    If prev = target Then Exit Function
    If prev = "予約済み" Then
        If target <> "実施済み" And target <> "来訪なし" And (target <> "取消" Or correction) Then Err.Raise 5, , "変更できない予約状態です。"
    ElseIf Not (correction And (prev = "実施済み" Or prev = "来訪なし") And target = "予約済み") Then
        Err.Raise 5, , "変更できない予約状態です。"
    End If
    If target <> "取消" And W(5).Cells(r, 4).Value2 > CDbl(Date) Then Err.Raise 5, , "未来の面会は実績確定できません。"
    If target = "来訪なし" And W(5).Cells(r, 4).Value2 + W(5).Cells(r, 6).Value2 > CDbl(Now) Then Err.Raise 5, , "予定終了時刻までは来訪なしにできません。"
    If Not (correction And prev = "予約済み" And target = "実施済み") Then
        If MsgBox(W(5).Cells(r, 3).Value2 & " " & Format$(W(5).Cells(r, 4).Value2, "yyyy-mm-dd") & " " & Format$(W(5).Cells(r, 5).Value2, "hh:mm") & "～" & Format$(W(5).Cells(r, 6).Value2, "hh:mm") & IIf(target = "取消", " の予約をキャンセルしますか？", " を " & target & " に変更しますか？"), vbYesNo + vbDefaultButton2) <> vbYes Then Exit Function
    End If
    Dim previousStamp As Variant
    previousStamp = W(5).Cells(r, 12).Value2
    changed = True
    W(5).Cells(r, 10).Value2 = target
    W(5).Cells(r, 12).Value2 = IIf(target = "実施済み" Or target = "来訪なし", Format$(Now, "yyyy-mm-dd") & "T" & Format$(Now, "hh:nn:ss"), "")
    SaveDb 5
    changed = False
    ChangeVisitStatus = True
    Exit Function
Failed:
    why = Err.Description
    If changed Then
        W(5).Cells(r, 10).Value2 = prev
        W(5).Cells(r, 12).Value2 = previousStamp
    End If
    Err.Raise 5, , why
End Function

Public Sub CancelVisit()
    On Error GoTo Failed
    GuardWrite: CheckSaved
    SyncVisitClock
    Application.Calculate
    GuardSelection
    If Len(CStr(W(8).Range(ChangeIdCell).Value2)) > 0 Then Err.Raise 5, , "先に「変更をやめる」を押してください。"
    If Not ChangeVisitStatus(VisitId(W(1).Range("B13").Value2), "取消", PositiveInt(W(1).Range("L6").Value2), False) Then Exit Sub
    autoBusy = True
    ClearChange
    W(8).Range("B9:F9").ClearContents
    ClearDraft
    RefreshNext
    autoBusy = False
    MsgBox "予約をキャンセルしました。", vbInformation
    Exit Sub
Failed:
    autoBusy = False
    If Err.Description = ConflictMessage Then
        OfferReloadAfterConflict
    Else
        MsgBox Err.Description, vbExclamation
    End If
End Sub
' Excel owns these settings at application scope. Restore them on every
' workbook switch, including when opening a second workbook for a backup.
Public Sub StartCompactView()
    compactRequested = True
    ApplyCompactView
End Sub

Public Sub ApplyCompactView()
    If Not compactRequested Or compactApplied Then Exit Sub
    If Not Application.ActiveWorkbook Is ThisWorkbook Then Exit Sub
    On Error GoTo Failed
    previousFullScreen = Application.DisplayFullScreen
    compactApplied = True
    If Not previousFullScreen Then Application.DisplayFullScreen = True
    previousFormulaBar = Application.DisplayFormulaBar
    previousStatusBar = Application.DisplayStatusBar
    fullScreenBarsSaved = True
    Application.DisplayFormulaBar = False
    Application.DisplayStatusBar = False
    Exit Sub
Failed:
    RestoreWindowView
End Sub

Public Sub RestoreWindowView()
    If Not compactApplied Then Exit Sub
    On Error Resume Next
    compactApplied = False
    If fullScreenBarsSaved Then
        Application.DisplayFormulaBar = previousFormulaBar
        Application.DisplayStatusBar = previousStatusBar
        fullScreenBarsSaved = False
    End If
    Application.DisplayFullScreen = previousFullScreen
End Sub

Public Sub StopCompactView()
    compactRequested = False
    RestoreWindowView
End Sub

Public Sub ToggleCompactView()
    If compactApplied Then
        StopCompactView
    Else
        StartCompactView
    End If
End Sub

Public Sub ShowGuide()
    W(8).Activate
    W(8).Range("B4").Select
    ' Row 2 is hidden; the third visible row is the resident field on row 4.
    With ActiveWindow
        If Not .FreezePanes Or .SplitRow <> 4 Or .SplitColumn <> 0 Then
            .FreezePanes = False
            .Split = False
            .ScrollRow = 1
            .ScrollColumn = 1
            .SplitColumn = 0
            .SplitRow = 4
            .FreezePanes = True
        End If
        .ScrollRow = 5
        .ScrollColumn = 1
    End With
End Sub
Public Sub ShowAllCalendar()
    On Error GoTo Failed
    If loaded Then
        autoBusy = True
        ClearChange
        W(1).Range("L4:O4").ClearContents
        W(8).Range("B4:F4,B9:F9,B16:F18,B20:F21").ClearContents
        DiscardChoices
        FilterResidents
        ClearNext
        Application.Calculate
        RefreshUI
    End If
    autoBusy = False
    ShowCalendar
    Exit Sub
Failed:
    autoBusy = False
    MsgBox Err.Description, vbExclamation
End Sub
Public Sub ShowHome(): ShowGuide: End Sub
Public Sub ShowPeople(): W(2).Activate: End Sub
Public Sub ShowSchedule(): W(3).Activate: End Sub
Public Sub ShowPolicy(): W(4).Activate: End Sub
Public Sub ShowVisits(): W(5).Activate: End Sub


Private Function ValidCalendarStart(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If Not IsNumeric(v) Or VarType(v) = vbString Or VarType(v) = vbBoolean Then Exit Function
    ValidCalendarStart = (CDbl(v) = Fix(CDbl(v)) And CDbl(v) >= CDbl(DateSerial(1900, 3, 1)) And CDbl(v) <= CDbl(DateSerial(9999, 11, 30)))
End Function

Private Sub ShiftCalendar(ByVal delta As Long)
    On Error GoTo Failed
    Dim d As Date
    If delta = 0 Then
        d = Date
    Else
        d = DateAdd("m", delta, CDate(W(6).Range("B3").Value2))
    End If
    If Not ValidCalendarStart(CDbl(d)) Then Err.Raise 5, , "表示開始日が範囲外です。"
    W(6).Range("B3").Value2 = CDbl(d)
    RefreshCalendarNotes
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
Public Sub CalendarPrevious()
    ShiftCalendar -1
End Sub
Public Sub CalendarNext()
    ShiftCalendar 1
End Sub
Public Sub CalendarMonth()
    W(6).Range("B3").Value2 = CDbl(DateSerial(Year(Date), Month(Date), 1))
    CalendarChanged
End Sub
Public Sub CalendarToday()
    ShiftCalendar 0
End Sub
Public Sub CalendarChanged()
    Dim wasBusy As Boolean
    If autoBusy Or Not loaded Then Exit Sub
    wasBusy = autoBusy
    autoBusy = True
    On Error GoTo Finally
    W(6).Range("B3").NumberFormat = "yyyy-mm-dd"
    If Not ValidCalendarStart(W(6).Range("B3").Value2) Then
        W(6).Range("B3").Formula = "='氏名検索'!$AZ$1"
        MsgBox "表示開始日が範囲外です。", vbExclamation
    End If
    RefreshCalendarNotes
Finally:
    autoBusy = wasBusy
End Sub

Public Sub ShowCalendar()
    W(6).Activate
    RefreshCalendarNotes
End Sub

Private Function VisitDetails(ByVal relation As Variant, ByVal visitors As Variant) As String
    VisitDetails = "続柄：" & CStr(relation) & vbLf & "人数：" & CStr(visitors) & " 人"
End Function

Public Sub CalendarSelection(ByVal target As Range)
    Dim weekStart As Long, position As Long, day As Variant, hit As Variant, info As String
    If Not loaded Or calendarNotesBusy Then Exit Sub
    On Error GoTo Failed
    info = "予約セルを選択すると続柄と人数を表示します。橙色は要確認。済の詳細は全件一覧へ。"
    If target.CountLarge = 1 And target.Column <= 7 And target.Row >= 9 And target.Row <= 53 Then
        weekStart = 7 + 8 * ((target.Row - 7) \ 8)
        position = target.Row - weekStart - 1
        If position >= 1 And position <= 5 And target.Value2 <> "" Then
            day = W(6).Cells(weekStart, target.Column).Value2
            hit = Application.Match(CDbl(day) * 10000# + position, W(5).Range("U8:U3007"), 0)
            If Not IsError(hit) Then
                info = Format$(day, "m/d") & "  " & target.Value2 & "    " & Replace(VisitDetails(W(5).Cells(hit + 7, 8).Value2, W(5).Cells(hit + 7, 9).Value2), vbLf, "    ")
            End If
        End If
    End If
    W(6).Range("A5").Value2 = info
    Exit Sub
Failed:
    W(6).Range("A5").Value2 = "詳細は全件一覧で確認してください。"
End Sub

Private Sub SetBookingNote(ByVal booking As Range, ByVal message As String)
    Dim memo As Comment
    Set memo = booking.Comment
    If Len(message) = 0 Then
        If Not memo Is Nothing Then memo.Delete
        Exit Sub
    End If
    If memo Is Nothing Then
        Set memo = booking.AddComment(message)
    ElseIf memo.Text <> message Then
        memo.Text Text:=message
    End If
    memo.Visible = False
    memo.Shape.Width = 145
    memo.Shape.Height = 56
End Sub

Public Sub RefreshCalendarNotes()
    Dim sh As Worksheet, data As Variant, keys As Object, day As Variant, i As Long, weekStart As Long, col As Long, j As Long
    Dim key As String, message As String, booking As Range, wasProtected As Boolean, failedCount As Long, reason As String
    If calendarNotesBusy Or Not loaded Then Exit Sub
    calendarNotesBusy = True
    On Error GoTo Failed
    Set sh = W(6)
    Application.Calculate
    Set keys = CreateObject("Scripting.Dictionary")
    data = W(5).Range("A8:U" & LastRow(5)).Value2
    For i = 1 To UBound(data, 1)
        If IsNumeric(data(i, 21)) Then
            If data(i, 21) > 0 Then keys(CStr(data(i, 21))) = VisitDetails(data(i, 8), data(i, 9))
        End If
    Next
    wasProtected = sh.ProtectContents Or sh.ProtectDrawingObjects
    If wasProtected Then sh.Unprotect
    For weekStart = 7 To 47 Step 8
        For col = 1 To 7
            day = sh.Cells(weekStart, col).Value2
            For j = 1 To 5
                Set booking = sh.Cells(weekStart + 1 + j, col)
                message = ""
                If IsNumeric(day) And booking.Value2 <> "" Then
                    key = CStr(CDbl(day) * 10000# + j)
                    If keys.Exists(key) Then message = keys(key)
                End If
                On Error Resume Next
                Err.Clear
                SetBookingNote booking, message
                If Err.Number <> 0 Then
                    failedCount = failedCount + 1
                    Debug.Print booking.Address, Err.Description
                    Err.Clear
                End If
                On Error GoTo Failed
            Next
        Next
    Next
    GoTo Finish
Failed:
    reason = Err.Description
    Resume Finish
Finish:
    On Error Resume Next
    If wasProtected Then
        Err.Clear
        sh.Protect UserInterfaceOnly:=True
        If Err.Number <> 0 Then MsgBox "カレンダーの再保護に失敗しました。" & Err.Description, vbExclamation
    End If
    calendarNotesBusy = False
    If failedCount > 0 Or Len(reason) > 0 Then
        sh.Range("A5").Value2 = "メモの更新に失敗しました。予約セルを選択するか全件一覧で確認してください。"
    ElseIf ActiveSheet Is sh Then
        CalendarSelection ActiveCell
    Else
        CalendarSelection sh.Range("B3")
    End If
End Sub
Public Sub ShowMonthlyList()
    W(7).Activate
    On Error Resume Next
    W(7).PageSetup.PrintArea = "$A$1:$H$" & (7 + CLng(W(6).Range("F3").Value2))
    On Error GoTo 0
End Sub

Private Sub CalculatePending()
    ' Automatic Excel already recalculates after each VBA write. SheetChange
    ' can also run before that pass, so flush pending dependencies when needed.
    If Application.Calculation = xlCalculationManual Or Application.CalculationState <> xlDone Then Application.Calculate
End Sub

Private Sub ClearNext()
    W(1).Range("L5:N5,P5:R5").ClearContents
End Sub

Private Sub SetNext(ByVal message As String)
    W(1).Range("L5").Value2 = W(1).Range("L6").Value2
    W(1).Range("M5").Value2 = W(1).Range("B4").Value2
    W(1).Range("N5").NumberFormat = "@"
    W(1).Range("N5").Value2 = message
    CalculatePending
End Sub

Private Sub RefreshPicker(ByVal field As String, ByVal candidates As String, ByVal strict As Boolean)
    ' Match/INDEX outputs are packed at the top, followed by formulas returning "".
    Dim source As Range, values As Variant, n As Long
    Set source = W(8).Range(candidates)
    values = source.Value2
    For n = UBound(values, 1) To 1 Step -1
        If IsError(values(n, 1)) Then Err.Raise 5, , field & " の候補を計算できません。"
        If Len(CStr(values(n, 1))) > 0 Then Exit For
    Next
    If n = 0 Then n = 1
    InstallReceptionList field, source.Resize(n, 1), strict
End Sub

Private Sub RefreshPickers()
    RefreshPicker "B4", "M17:M516", False
    RefreshPicker BookingCell, "N40:N239", True
    RefreshPicker VisitDateCell, "Q40:Q129", False
    RefreshPicker SlotCell, "Z40:Z239", True
    RefreshPicker StartCell, "R40:R239", False
    RefreshPicker EndCell, "S40:S239", False
End Sub

Private Sub DiscardChoices()
    Erase pending
    Erase marked
    W(8).Shapes("DraftHint").Visible = msoFalse
End Sub

Private Function HasChoices() As Boolean
    HasChoices = Not (IsEmpty(pending(PickTime)) And IsEmpty(pending(PickRelation)) And IsEmpty(pending(PickCount)))
End Function

' Transfer button values to the existing validation formulas only at a boundary.
' Never let these internal writes enter HomeChanged as fresh input.
Private Sub FlushChoices()
    If Not HasChoices() Then Exit Sub
    Dim oldMode As XlCalculation, events As Boolean, reason As String, sh As Worksheet
    Set sh = W(8)
    oldMode = Application.Calculation
    events = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    If oldMode <> xlCalculationManual Then Application.Calculation = xlCalculationManual
    If Not IsEmpty(pending(PickTime)) Then sh.Range(SlotCell).Value2 = pending(PickTime)
    If Not IsEmpty(pending(PickRelation)) Then sh.Range(RelationCell).Value2 = pending(PickRelation)
    If Not IsEmpty(pending(PickCount)) Then sh.Range(VisitorsCell).Value2 = pending(PickCount)
    Erase pending
    sh.Shapes("DraftHint").Visible = msoFalse
RestoreState:
    On Error Resume Next
    Err.Clear
    If oldMode <> xlCalculationManual Then Application.Calculation = oldMode
    Application.EnableEvents = events
    If Err.Number <> 0 Then reason = reason & " Excel設定の復元に失敗しました。" & Err.Description
    On Error GoTo 0
    If Len(reason) > 0 Then Err.Raise 5, , reason
    Exit Sub
Failed:
    reason = Err.Description
    Resume RestoreState
End Sub

Private Sub ClearDraft()
    DiscardChoices
    W(8).Range("B16:F18,B20:F21").ClearContents
End Sub

Private Sub ResetNameInput(Optional ByVal selectedLabel As String = "")
    ' Batch the same dependent edits as Calc's batch_search. Excel settings
    ' apply to other workbooks too, so restore the caller's exact state.
    Dim oldMode As XlCalculation, events As Boolean, redraw As Boolean, reason As String
    oldMode = Application.Calculation
    events = Application.EnableEvents
    redraw = Application.ScreenUpdating
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    If oldMode <> xlCalculationManual Then Application.Calculation = xlCalculationManual
    If Len(selectedLabel) > 0 Then W(8).Range("B4").Value2 = selectedLabel
    SyncVisitClock
    SearchResident
RestoreState:
    On Error Resume Next
    Err.Clear
    If oldMode <> xlCalculationManual Then Application.Calculation = oldMode
    Application.ScreenUpdating = redraw
    Application.EnableEvents = events
    If Err.Number <> 0 Then reason = reason & " Excel設定の復元に失敗しました。" & Err.Description
    On Error GoTo 0
    If Len(reason) > 0 Then Err.Raise 5, , reason
    Exit Sub
Failed:
    reason = Err.Description
    Resume RestoreState
End Sub

Private Sub RebuildResidentIndex()
    Dim rowsData As Variant, i As Long, kana As String
    rowsData = W(2).Range("A8:G507").Value2
    ' Use the existing display labels, including room and ID for duplicates.
    W(8).Range("P40:P539").Calculate
    residentLabels = W(8).Range("P40:P539").Value2
    Set labelIndex = CreateObject("Scripting.Dictionary")
    Erase residentKeys
    For i = 1 To UBound(rowsData, 1)
        If Len(CStr(rowsData(i, 1))) > 0 Then
            kana = Replace(Replace(CStr(rowsData(i, 3)), " ", ""), "　", "")
            residentKeys(i) = LCase$(rowsData(i, 2) & " " & rowsData(i, 4) & " " & kana)
            labelIndex.Add LCase$(CStr(residentLabels(i, 1))), i
        End If
    Next
End Sub

Private Sub FilterResidents()
    Dim ranks(1 To 500, 1 To 1) As Variant, labels(1 To 500, 1 To 1) As Variant
    Dim query As String, words As Variant, word As Variant, count As Long
    Dim i As Long, chosen As Long, matches As Boolean, firstHit As Long
    query = LCase$(CStr(W(8).Range("B4").Value2))
    If Len(query) = 0 Then
        For i = 1 To UBound(residentKeys)
            If Len(residentKeys(i)) > 0 Then
                count = count + 1
                labels(count, 1) = residentLabels(i, 1)
            End If
        Next
    ElseIf labelIndex.Exists(query) Then
        chosen = labelIndex(query)
        count = 1
        ranks(chosen, 1) = 1
        labels(1, 1) = residentLabels(chosen, 1)
    Else
        query = Application.WorksheetFunction.Trim(Replace(query, "　", " "))
        words = Split(query, " ")
        If UBound(words) < 8 Then
            For i = 1 To UBound(residentKeys)
                If Len(residentKeys(i)) > 0 Then
                    matches = True
                    For Each word In words
                        If InStr(1, residentKeys(i), CStr(word), vbBinaryCompare) = 0 Then
                            matches = False
                            Exit For
                        End If
                    Next
                    If matches Then
                        count = count + 1
                        If count = 1 Then firstHit = i
                        labels(count, 1) = residentLabels(i, 1)
                        If Len(query) > 0 Then ranks(i, 1) = count
                    End If
                End If
            Next
        End If
        If count = 1 And Len(query) > 0 Then
            chosen = firstHit
            W(8).Range("B4").Value2 = labels(1, 1)
        End If
    End If
    ' One bulk write per destination also clears all stale candidates.
    W(2).Range("H8:H507").Value2 = ranks
    W(8).Range("M17:M516").Value2 = labels
    W(8).Range("V4").Value2 = chosen
End Sub

Private Sub SearchResident()
    DiscardChoices
    W(8).Range("X4,X6,B9:F9,B15:F18,B20:F21").ClearContents
    FilterResidents
    W(1).Range("O4").Value2 = W(8).Range("B4").Value2
    ClearNext
    CalculatePending
    If W(1).Range("L6").Value2 = "" Or W(1).Range("L7").Value2 <> "" Then
        If W(8).Range("V8").Value2 = 1 Then W(8).Range(VisitDateCell).Value2 = W(1).Range("O40").Value2
        RefreshUI
    Else
        RefreshNext True
    End If
End Sub

Private Sub ChooseResident(ByVal idx As Long, ByVal buttonName As String)
    If autoBusy Or Not loaded Then Exit Sub
    On Error GoTo Failed
    autoBusy = True
    CalculatePending
    Dim labelText As String
    labelText = CStr(W(8).Cells(16 + idx, 13).Value2)
    If labelText = "" Or labelText <> W(8).Buttons(buttonName).Caption Or W(8).Range("B4").Value2 <> W(1).Range("O4").Value2 Or W(1).Range("L6").Value2 <> "" Or Val(W(1).Range("D4").Value2) < 2 Then Err.Raise 5, , "候補が変わりました。氏名を再検索してください。"
    ResetNameInput labelText
    autoBusy = False
    Exit Sub
Failed:
    autoBusy = False
    MsgBox Err.Description, vbExclamation
End Sub
Public Sub ChooseFirst()
    ChooseResident 1, "ChooseFirst"
End Sub
Public Sub ChooseSecond()
    ChooseResident 2, "ChooseSecond"
End Sub
Public Sub ChooseThird()
    ChooseResident 3, "ChooseThird"
End Sub
Public Sub ChooseFourth()
    ChooseResident 4, "ChooseFourth"
End Sub

' All business decisions and visibility flags are spreadsheet formulas.
Private Sub RefreshUI()
    On Error GoTo Failed
    Dim sh As Worksheet, reason As String, phase As String, redraw As Boolean
    redraw = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set sh = W(8)
    FlushChoices
    phase = "再計算"
    CalculatePending
    sh.Unprotect
    phase = "表示行"
    If sh.Range("V6").Value2 = 1 Then
        If Val(W(1).Range("B7").Value2) + Val(W(1).Range("F7").Value2) = 1 And sh.Range("B9").Value2 = "" Then
            sh.Range("B9").Value2 = sh.Range("N40").Value2
            CalculatePending
        End If
    End If
    sh.Rows(6).Hidden = (sh.Range("V5").Value2 <> 1)
    ' Keep a decision visible even when neither section has a heading.
    sh.Rows(7).Hidden = (sh.Range("V5").Value2 <> 1 Or sh.Range("V6").Value2 = 1 Or sh.Range("V7").Value2 = 1)
    Dim editing As Boolean
    editing = Len(CStr(sh.Range(ChangeIdCell).Value2)) > 0
    sh.Rows("8:11").Hidden = (sh.Range("V6").Value2 <> 1)
    sh.Rows(10).Hidden = Not editing
    If editing Then
        sh.Rows(9).Hidden = True
        sh.Rows(11).Hidden = True
    End If
    sh.Rows("13:15").Hidden = (sh.Range("V7").Value2 <> 1)
    sh.Rows("16:16").Hidden = True
    sh.Rows("17:18").Hidden = (sh.Range("V8").Value2 <> 1)
    sh.Rows("19:19").Hidden = True
    sh.Rows("20:22").Hidden = True
    Dim ready As Boolean
    ready = sh.Range("V10").Value2 = 1
    sh.Rows("23:23").Hidden = True
    phase = "氏名候補ボタン"
    Dim countNames As Long, idx As Long, actions As Variant, areas As Variant
    If sh.Range("V5").Value2 <> 1 And sh.Range("B4").Value2 <> "" Then countNames = Val(W(1).Range("D4").Value2)
    If countNames < 2 Then countNames = 0
    sh.Rows(5).Hidden = (sh.Range("V5").Value2 = 1 Or (countNames >= 2 And countNames <= 4))
    sh.Rows(24).Hidden = (countNames = 0)
    sh.Rows(25).Hidden = (countNames < 3)
    sh.Rows(27).Hidden = (sh.Range("V11").Value2 <> 1)
    RenderReceptionChoices sh
    sh.Rows(109).Hidden = True
    sh.Rows(110).Hidden = Not (editing Or sh.Range("V7").Value2 = 1)
    actions = Array("ChooseFirst", "ChooseSecond", "ChooseThird", "ChooseFourth")
    areas = Array("A24:C24", "D24:F24", "A25:C25", "D25:F25")
    For idx = 0 To 3
        PositionButton CStr(actions(idx)), CStr(areas(idx)), idx < countNames
        If idx < countNames Then
            sh.Buttons(actions(idx)).Caption = CStr(sh.Cells(17 + idx, 13).Value2)
            sh.Shapes(actions(idx)).AlternativeText = "対象者を選択 " & sh.Buttons(actions(idx)).Caption
        End If
    Next
    phase = "入力候補"
    If loaded Then
        If sh.Range("V5").Value2 = 1 Then
            RefreshPickers
        Else
            RefreshPicker "B4", "M17:M516", False
        End If
    End If
    phase = "予約ボタン"
    PositionButton "ShowCalendar", "E6:F6", sh.Range("V5").Value2 = 1
    PositionButton "CancelVisit", "D11:F11", sh.Range("V6").Value2 = 1 And Not editing
    PositionButton "StartChange", IIf(editing, "E110:F110", "B11:C11"), editing Or (sh.Range("V6").Value2 = 1 And Val(W(1).Range("B7").Value2) > 0)
    sh.Buttons("StartChange").Caption = IIf(editing, "変更をやめる", "予約を変更")
    sh.Shapes("StartChange").AlternativeText = sh.Buttons("StartChange").Caption
    ' The action label changes only when entering or leaving edit mode.
    sh.Buttons("RegisterVisit").Caption = IIf(editing, "変更を確定", "予約を確定")
    sh.Shapes("RegisterVisit").AlternativeText = sh.Buttons("RegisterVisit").Caption
    PositionButton "RegisterVisit", "A110:D110", ready
    With sh.Buttons("RegisterVisit")
        .Font.Bold = True
        .Font.Color = RGB(21, 87, 160)
    End With
    If sh.Range("V12").Value2 <> sh.Range("B15").Value2 Then sh.Range("V12").Value2 = sh.Range("B15").Value2
    Application.ScreenUpdating = redraw
    sh.Protect UserInterfaceOnly:=True
    Exit Sub
Failed:
    reason = Err.Description
    Application.ScreenUpdating = redraw
    sh.Protect UserInterfaceOnly:=True
    Err.Raise 5, , "受付の更新に失敗しました（" & phase & "）" & vbCrLf & reason
End Sub

Private Function ButtonLimit(ByVal key As String, ByVal defaultValue As Long) As Long
    Dim hit As Variant
    hit = Application.Match(key, W(4).Range("A8:A20"), 0)
    ButtonLimit = defaultValue
    If Not IsError(hit) Then ButtonLimit = CLng(W(4).Cells(CLng(hit) + 7, 2).Value2)
End Function

Private Function ChoiceCount(ByVal kind As String) As Long
    If kind = "slot" Then
        ChoiceCount = Application.CountIf(W(8).Range("W40:W239"), "?*")
    ElseIf kind = "relation" Then
        ChoiceCount = UBound(RelationshipChoices(CStr(PolicySetting("relationship_options")))) + 1
    Else
        ChoiceCount = PositiveInt(PolicySetting("max_visitors"))
    End If
End Function

Private Function ChoiceAddress(ByVal firstRow As Long, ByVal i As Long) As String
    Dim col As Long, r As Long
    col = (i Mod 3) * 2
    r = firstRow + i \ 3
    ChoiceAddress = Chr$(65 + col) & r & ":" & Chr$(66 + col) & r
End Function

Private Sub RenderReceptionChoices(ByVal sh As Worksheet)
    Dim kind As Variant, firstRow As Long, physical As Long, limit As Long, count As Long
    Dim shown As Boolean, active As Boolean, i As Long, n As Long, addr As String, key As String
    Dim groups As New Collection, choiceGroup As Variant
    Dim visibleRows As Long
    For Each kind In Array("slot", "relation", "visitors")
        count = 0
        If kind = "slot" Then
            firstRow = 29: physical = 24: n = 67
            limit = ButtonLimit("max_time_slot_buttons", 24)
            active = sh.Range("V11").Value2 = 1
        Else
            firstRow = IIf(kind = "relation", 99, 105): physical = 12: n = 4
            limit = ButtonLimit("max_choice_buttons", 8)
            active = sh.Range("V7").Value2 = 1
        End If
        If loaded And active Then count = ChoiceCount(CStr(kind))
        Dim fallbackRow As Long
        fallbackRow = IIf(kind = "slot", 16, IIf(kind = "relation", 20, 21))
        sh.Rows(fallbackRow).Hidden = Not (active And count > limit)
        If kind <> "slot" Then
            active = active And count <= limit
            sh.Rows(firstRow - 1).Hidden = Not active
        End If
        groups.Add Array(kind, firstRow, physical, IIf(active And count <= limit, count, 0))
        visibleRows = 0
        If active Then visibleRows = (count + 2) \ 3
        If visibleRows > 0 Then sh.Rows(firstRow).Resize(visibleRows).Hidden = False
        If visibleRows < n Then sh.Rows(firstRow + visibleRows).Resize(n - visibleRows).Hidden = True
    Next
    sh.Rows("96:97").Hidden = True
    sh.Rows("103:103").Hidden = True
    sh.Rows("111:228").Hidden = True
    ' Align choices only after all preceding rows have been folded.
    Erase marked
    For Each choiceGroup In groups
        kind = choiceGroup(0): firstRow = choiceGroup(1): physical = choiceGroup(2): count = choiceGroup(3)
        For i = 0 To physical - 1
            addr = ChoiceAddress(firstRow, i)
            key = "choice_" & kind & "_" & i
            shown = i < count
            If kind = "slot" Then shown = shown And W(1).Cells(40 + i, 5).Value2 = "可能"
            PositionButton key, addr, shown
            If shown Then PaintChoice sh, key, addr
        Next
    Next
End Sub

Private Function PickGroup(ByVal kind As String) As Long
    Select Case kind
        Case "slot": PickGroup = PickTime
        Case "relation": PickGroup = PickRelation
        Case "visitors": PickGroup = PickCount
        Case Else: Err.Raise 5, , "選択項目が不明です。"
    End Select
End Function

Private Sub PaintChoice(ByVal sh As Worksheet, ByVal key As String, ByVal addr As String, Optional ByVal mark As Long = -1)
    Dim label As String, selected As Boolean
    label = CStr(sh.Range(addr).Cells(1, 1).Value2)
    selected = Left$(label, 2) = ChrW(&H2713) & " "
    If mark >= 0 Then
        If selected Then label = Mid$(label, 3)
        selected = (mark = 1)
        If selected Then label = ChrW(&H2713) & " " & label
    End If
    ' Use the shape text rather than assigning Caption on a pressed Forms button.
    sh.Shapes(key).TextFrame.Characters.Text = label
    With sh.Buttons(key)
        .Font.Size = 10
        .Font.Bold = selected
        .Font.Color = IIf(selected, RGB(21, 87, 160), IIf(Left$(key, 12) = "choice_slot_", RGB(23, 96, 43), RGB(34, 34, 34)))
    End With
    sh.Shapes(key).AlternativeText = "選択 " & label
    If selected Then marked(PickGroup(Split(key, "_")(1))) = key
End Sub

Private Sub ShowDraft(ByVal sh As Worksheet)
    Dim prompt As String, visitors As Variant, hint As Shape
    Set hint = sh.Shapes("DraftHint")
    If IsEmpty(pending(PickTime)) And sh.Range("V9").Value2 <> 1 Then
        ' Leave the formula visible for date, manual time and no-slot guidance.
        hint.Visible = msoFalse
        PositionButton "RegisterVisit", "A110:D110", False
        Exit Sub
    End If
    If IsEmpty(pending(PickRelation)) And Not CBool(sh.Range("X7").Value2) Then
        prompt = "続柄を選択してください"
    ElseIf IsEmpty(pending(PickCount)) Then
        visitors = sh.Range(VisitorsCell).Value2
        If VarType(visitors) <> vbDouble Then
            prompt = "人数を選択してください"
        ElseIf visitors < 1 Or visitors <> Fix(visitors) Or visitors > CLng(PolicySetting("max_visitors")) Then
            prompt = "人数を選択してください"
        End If
    End If
    PositionButton "RegisterVisit", "A110:D110", Len(prompt) = 0
    If Len(prompt) = 0 Then
        hint.Visible = msoFalse
    Else
        hint.TextFrame.Characters.Text = prompt
        hint.AlternativeText = prompt
        PositionButton "DraftHint", "A110:D110", True
    End If
End Sub

Public Sub ChooseReception()
    On Error GoTo Failed
    ApplyChoice CStr(Application.Caller)
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub ApplyChoice(ByVal key As String)
    Dim parts As Variant, group As Long, i As Long, firstRow As Long, sourceCol As Long
    Dim sh As Worksheet, prior As String, v As Variant, reason As String
    Dim previousValue As Variant, editingButtons As Boolean, restoreProtection As Boolean
    If Not loaded Or autoBusy Then Exit Sub
    On Error GoTo Failed
    parts = Split(key, "_")
    If UBound(parts) <> 2 Then Exit Sub
    group = PickGroup(CStr(parts(1))): i = CLng(parts(2))
    Set sh = W(8)
    If Not sh.Shapes(key).Visible Or sh.Range("V7").Value2 <> 1 Then Exit Sub
    autoBusy = True
    Select Case group
        Case PickTime
            If sh.Range("V11").Value2 <> 1 Or W(1).Cells(40 + i, 5).Value2 <> "可能" Then GoTo Done
            If sh.Range(VisitDateCell).Value2 + W(1).Cells(40 + i, 2).Value2 < CDbl(Now) Then
                SyncVisitClock
                RefreshUI
                GoTo Done
            End If
            firstRow = 29: sourceCol = 23
        Case PickRelation
            firstRow = 99: sourceCol = 20
        Case PickCount
            firstRow = 105: sourceCol = 21
    End Select
    v = sh.Cells(40 + i, sourceCol).Value2
    If Len(CStr(v)) = 0 Then GoTo Done
    prior = marked(group)
    If prior = key Then GoTo Done
    previousValue = pending(group)
    ' UserInterfaceOnly still prevents editing Forms controls in some Excel versions.
    restoreProtection = sh.ProtectContents Or sh.ProtectDrawingObjects
    If restoreProtection Then sh.Unprotect
    editingButtons = True
    If Len(prior) > 0 Then PaintChoice sh, prior, ChoiceAddress(firstRow, CLng(Split(prior, "_")(2))), 0
    PaintChoice sh, key, ChoiceAddress(firstRow, i), 1
    pending(group) = v
    ShowDraft sh
Done:
    On Error Resume Next
    If restoreProtection Then
        Err.Clear
        sh.Protect UserInterfaceOnly:=True
        If Err.Number <> 0 Then reason = reason & " 受付シートを再保護できませんでした。" & Err.Description
    End If
    autoBusy = False
    On Error GoTo 0
    If Len(reason) > 0 Then Err.Raise 5, , "選択ボタン " & key & "：" & reason
    Exit Sub
Failed:
    reason = Err.Description
    Resume Rollback
Rollback:
    On Error Resume Next
    If editingButtons Then
        pending(group) = previousValue
        marked(group) = prior
        PaintChoice sh, key, ChoiceAddress(firstRow, i), 0
        If Len(prior) > 0 Then PaintChoice sh, prior, ChoiceAddress(firstRow, CLng(Split(prior, "_")(2))), 1
        ShowDraft sh
    End If
    GoTo Done
End Sub

Private Sub PositionButton(ByVal name As String, ByVal addr As String, ByVal shown As Boolean)
    Dim btn As Shape, rng As Range, inset As Double, placementMode As Long
    Set btn = W(8).Shapes(name)
    If Not shown And btn.Visible = msoFalse Then Exit Sub
    Set rng = W(8).Range(addr)
    If Not shown Then
        btn.Visible = msoFalse
        btn.Placement = xlFreeFloating
        Exit Sub
    End If
    If Left$(name, 7) = "choice_" Then
        ' Follow the cell without shrinking when Excel hides a row.
        placementMode = xlMove
        inset = 0.75
    Else
        placementMode = xlFreeFloating
        inset = 2
    End If
    If btn.Placement <> placementMode Then btn.Placement = placementMode
    If Abs(btn.Width - (rng.Width - 2 * inset)) > 0.25 Then btn.Width = rng.Width - 2 * inset
    If Abs(btn.Height - (rng.Height - 2 * inset)) > 0.25 Then btn.Height = rng.Height - 2 * inset
    If Abs(btn.Left - (rng.Left + inset)) > 0.25 Then btn.Left = rng.Left + inset
    If Abs(btn.Top - (rng.Top + inset)) > 0.25 Then btn.Top = rng.Top + inset
    If btn.Visible <> msoTrue Then btn.Visible = msoTrue
End Sub

Public Sub HomeChanged(ByVal target As Range)
    If autoBusy Or Not loaded Then Exit Sub
    On Error GoTo Failed
    autoBusy = True
    If W(8).Range("B4").Value2 <> W(1).Range("O4").Value2 Then
        ResetNameInput
    Else
        ' A dropdown or paste supersedes the corresponding pending button.
        If Not Intersect(target, W(8).Range(SlotCell)) Is Nothing Then pending(PickTime) = Empty
        If Not Intersect(target, W(8).Range(RelationCell)) Is Nothing Then pending(PickRelation) = Empty
        If Not Intersect(target, W(8).Range(VisitorsCell)) Is Nothing Then pending(PickCount) = Empty
        SyncVisitClock
        If Not EnforceMinimumDate(True) Then
            If W(8).Range(VisitDateCell).Value2 <> W(8).Range("V12").Value2 Then
                If Len(CStr(W(8).Range(ChangeIdCell).Value2)) > 0 Then
                    pending(PickTime) = Empty
                    W(8).Range("B16:F18").ClearContents
                Else
                    ClearDraft
                End If
            End If
        End If
        RefreshUI
    End If
    autoBusy = False
    Exit Sub
Failed:
    autoBusy = False
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub RefreshNext(Optional ByVal searchReady As Boolean = False)
    Dim wasBusy As Boolean, reason As String
    wasBusy = autoBusy
    On Error GoTo Failed
    autoBusy = True
    If Not searchReady Then
        FlushChoices
        SyncVisitClock
        ClearNext
        CalculatePending
    End If
    If W(1).Range("L6").Value2 <> "" Then
        ' Keep the first available day in an empty form. Preserve edited bookings.
        Dim useFirstDay As Boolean
        useFirstDay = W(8).Range("V7").Value2 = 1 And IsEmpty(W(8).Range(VisitDateCell).Value2) And IsEmpty(W(8).Range(SlotCell).Value2)
        SearchNext useFirstDay
    End If
    EnforceMinimumDate False
    If W(8).Range("V7").Value2 = 1 And Len(CStr(W(8).Range(VisitDateCell).Value2)) = 0 Then
        If IsNumeric(W(1).Range("P5").Value2) And W(1).Range("P5").Value2 > 0 Then
            W(8).Range(VisitDateCell).Value2 = W(1).Range("P5").Value2
        ElseIf W(1).Range("H6").Value2 = "看取り" And W(1).Range("O40").Value2 <= W(1).Range("U6").Value2 Then
            W(8).Range(VisitDateCell).Value2 = W(1).Range("O40").Value2
        End If
        CalculatePending
    End If
    RefreshUI
    autoBusy = wasBusy
    Exit Sub
Failed:
    reason = Err.Description
    autoBusy = wasBusy
    Err.Raise 5, , reason
End Sub

Private Function EnforceMinimumDate(ByVal showError As Boolean) As Boolean
    Dim v As Variant, minimum As Double, maximum As Double, valid As Boolean
    CalculatePending
    If W(8).Range("V7").Value2 <> 1 Then Exit Function
    W(8).Range(VisitDateCell).NumberFormat = "[$-411]yyyy/mm/dd""（""ddd""）"""
    v = W(8).Range(VisitDateCell).Value2
    If IsEmpty(v) Then Exit Function
    If Not IsError(v) Then
        If Len(CStr(v)) = 0 Then Exit Function
    End If
    minimum = W(1).Range("O40").Value2
    maximum = W(1).Range("U6").Value2
    If Not IsError(v) Then
        If IsNumeric(v) And VarType(v) <> vbString And VarType(v) <> vbBoolean Then
            valid = (CDbl(v) >= minimum And CDbl(v) <= maximum And CDbl(v) = Fix(CDbl(v)))
        End If
    End If
    If valid Then Exit Function
    W(8).Range("B15:F15").ClearContents
    ClearDraft
    EnforceMinimumDate = True
    If showError Then MsgBox "希望日は " & Format$(CDate(minimum), "yyyy-mm-dd") & " ～ " & Format$(CDate(maximum), "yyyy-mm-dd") & " の範囲で入力してください。", vbExclamation
End Function

Private Sub SearchNext(ByVal apply As Boolean)
    On Error GoTo Failed
    Dim originalDate As Variant, originalSlot As Variant
    Dim d As Long, firstDay As Long, today As Long, r As Long, bestRow As Long
    Dim slots As Variant, start As Double, finish As Double, best As Double, why As String
    Dim saved As Boolean, found As Boolean
    If W(1).Range("L6").Value2 = "" Then Err.Raise 5, , "対象者を選択してください。"
    why = W(1).Range("L7").Value2
    If Len(why) > 0 Then SetNext why: Exit Sub
    originalDate = W(8).Range(VisitDateCell).Formula
    originalSlot = W(8).Range(SlotCell).Formula
    saved = True
    today = CLng(Date)
    firstDay = today
    If IsNumeric(W(1).Range("H7").Value2) Then
        If W(1).Range("H7").Value2 > firstDay Then firstDay = CLng(W(1).Range("H7").Value2)
    End If
    For d = firstDay To Application.Min(firstDay + 29, CLng(W(1).Range("U6").Value2))
        If W(8).Range(VisitDateCell).Value2 <> d Then W(8).Range(VisitDateCell).Value2 = d
        CalculatePending
        slots = W(1).Range("A40:F239").Value2
        best = 2
        For r = 1 To UBound(slots, 1)
            If slots(r, 5) = "可能" Then
                If CDbl(slots(r, 2)) < best Then
                    best = CDbl(slots(r, 2))
                    start = best: finish = CDbl(slots(r, 3)): bestRow = r
                End If
            End If
        Next
        If best < 2 Then
            W(8).Range(SlotCell).Value2 = W(8).Range("W" & (39 + bestRow)).Value2
            CalculatePending
            If W(1).Range("B11").Value2 = "可能" Then
                W(1).Range("P5").Value2 = d
                W(1).Range("Q5").Value2 = start
                W(1).Range("R5").Value2 = finish
                SetNext Format$(CDate(d), "yyyy-mm-dd")
                If apply Then W(8).Range("B16:F16").ClearContents
                found = True
                GoTo Restore
            End If
        End If
    Next
    SetNext "探索範囲（最大30日）に空きなし"
Restore:
    If saved And (Not found Or Not apply) Then
        W(8).Range(VisitDateCell).Formula = originalDate
        W(8).Range(SlotCell).Formula = originalSlot
        CalculatePending
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
    Resume Restore
End Sub

' Value-only emergency workbook. Use persisted CSVs, not potentially edited sheets.
Private Function CsvRows(ByVal n As Long) As Collection
    Dim lines As Variant, i As Long, a As Variant, result As New Collection
    lines = Split(Replace(ReadCsvText(n), vbCrLf, vbLf), vbLf)
    If lines(0) <> Header(n) Then Err.Raise 5, , "CSVの見出し（列名・列順）が違います。"
    For i = 1 To UBound(lines)
        If Len(lines(i)) > 0 Then
            a = ParseLine(CStr(lines(i)), NCols(n))
            result.Add a
        End If
    Next
    Set CsvRows = result
End Function

Private Sub SnapshotHeader(ByVal sh As Worksheet, ByVal row As Long, ByVal labels As Variant)
    Dim i As Long
    For i = 0 To UBound(labels)
        sh.Cells(row, i + 1).Value2 = labels(i)
    Next
    With sh.Range(sh.Cells(row, 1), sh.Cells(row, UBound(labels) + 1))
        .Interior.Color = RGB(37, 74, 89)
        .Font.Color = vbWhite
        .Font.Bold = True
    End With
End Sub

Private Sub ShowBackupStatus(ByVal status As String)
    Dim sh As Worksheet, restoreProtection As Boolean, label As String
    On Error GoTo Cleanup
    Set sh = W(8)
    restoreProtection = sh.ProtectContents Or sh.ProtectDrawingObjects
    If restoreProtection Then sh.Unprotect
    label = "バックアップ（" & status & "）"
    With sh.Shapes("BackupNow")
        .TextFrame.Characters.Text = label
        .AlternativeText = label
    End With
Cleanup:
    If restoreProtection Then sh.Protect UserInterfaceOnly:=True
End Sub

Public Sub BackupNow()
    Dim b As Workbook, c As Worksheet, v As Worksheet, p As Worksheet, ins As Worksheet
    Dim people As Collection, visits As Collection, names As Object, last As Object, counts As Object
    Dim root As String, daily As String, tmp As String, stamp As String, a As Variant, i As Long, j As Long
    Dim dt As Date, finish As Date, monday As Date, week As Long, col As Long, rr As Long, vr As Long, pr As Long
    Dim key As String, label As String, oldAlerts As Boolean, reason As String
    If Not loaded Or ThisWorkbook.ReadOnly Then Exit Sub
    oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    AcquireDbLock
    Set people = CsvRows(2): Set visits = CsvRows(5)
    Set names = CreateObject("Scripting.Dictionary"): Set last = CreateObject("Scripting.Dictionary")
    Set counts = CreateObject("Scripting.Dictionary")
    For Each a In people
        names.Add a(1), a(2)
    Next
    For Each a In visits
        If Not names.Exists(a(2)) Then Err.Raise 5, , "予約の入居者IDが入居者一覧にありません。"
        If a(10) = "completed" And CDate(Decode(5, 4, CStr(a(4)))) <= Date Then
            If Not last.Exists(a(2)) Then last.Add a(2), a(4)
            If a(4) > last(a(2)) Then last(a(2)) = a(4)
        End If
        If (a(10) = "booked" Or a(10) = "completed") And CDate(Decode(5, 4, CStr(a(4)))) >= Date And CDate(Decode(5, 4, CStr(a(4)))) < DateAdd("m", 1, Date) Then
            key = a(4)
            If Not counts.Exists(key) Then counts.Add key, 0
            counts(key) = counts(key) + 1
        End If
    Next
    root = ThisWorkbook.Path & "\backup"
    If Dir(root, vbDirectory) = "" Then MkDir root
    If Dir(root & "\daily", vbDirectory) = "" Then MkDir root & "\daily"
    stamp = Format$(Now, "yyyymmdd_hhnnss") & "_" & Format$(Timer * 1000, "0")
    daily = root & "\daily\" & stamp
    MkDir daily
    For i = 2 To 5
        FileCopy DbPath(i), daily & "\" & DbName(i)
    Next
    Set b = Workbooks.Add(xlWBATWorksheet)
    Set c = b.Worksheets(1): c.Name = "月間カレンダー"
    Set v = b.Worksheets.Add(After:=c): v.Name = "全予約一覧"
    Set p = b.Worksheets.Add(After:=v): p.Name = "入居者一覧"
    Set ins = b.Worksheets.Add(After:=p): ins.Name = "緊急時の操作手順"
    For Each a In Array(c, v, p, ins)
        a.Cells(2, 1).Value2 = "出力日時: " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Next
    finish = DateAdd("m", 1, Date): monday = Date - Weekday(Date, vbMonday) + 1
    c.Cells(1, 1) = "面会予約カレンダー"
    c.Cells(3, 1) = Format$(Date, "yyyy-mm-dd") & " ～ " & Format$(finish - 1, "yyyy-mm-dd")
    SnapshotHeader c, 4, Array("月", "火", "水", "木", "金", "土", "日")
    rr = 5
    For week = 0 To 5
        If monday + week * 7 >= finish Then Exit For
        j = 1
        For col = 1 To 7
            dt = monday + week * 7 + col - 1: key = Format$(dt, "yyyy-mm-dd")
            If dt >= Date And dt < finish Then
                c.Cells(rr, col).Value2 = CDbl(dt)
                c.Cells(rr, col).NumberFormat = "yyyy-mm-dd"
                If counts.Exists(key) Then j = Application.Max(j, counts(key))
                i = rr + 1
                For Each a In visits
                    If a(4) = key And (a(10) = "booked" Or a(10) = "completed") Then
                        label = a(5) & "–" & a(6) & " " & names(a(2)) & " / " & a(7)
                        If a(10) = "completed" Then label = label & "（済）"
                        If a(10) = "booked" And dt + CDbl(Decode(5, 6, CStr(a(6)))) <= CDbl(Now) Then label = label & "（未確定）"
                        c.Cells(i, col).Value2 = label: i = i + 1
                    End If
                Next
                If i > rr + 2 Then c.Range(c.Cells(rr + 1, col), c.Cells(i - 1, col)).Sort Key1:=c.Cells(rr + 1, col), Order1:=xlAscending, Header:=xlNo
            End If
        Next
        c.Range(c.Cells(rr, 1), c.Cells(rr, 7)).Interior.Color = RGB(231, 239, 242)
        rr = rr + j + 2
    Next
    c.Columns("A:G").ColumnWidth = 28
    c.Range("A5:G" & rr).WrapText = True
    c.Range("A5:G" & rr).Rows.RowHeight = 31
    v.Cells(1, 1) = "全未来予約・期間内実施済み・過去未確定"
    SnapshotHeader v, 3, Array("予約ID", "日付", "開始", "終了", "氏名", "所属", "続柄", "人数", "状態")
    vr = 4
    For Each a In visits
        If a(10) = "booked" Or (a(10) = "completed" And CDate(Decode(5, 4, CStr(a(4)))) >= Date And CDate(Decode(5, 4, CStr(a(4)))) < finish) Then
            v.Cells(vr, 1) = a(1): v.Cells(vr, 2) = CDbl(CDate(Decode(5, 4, CStr(a(4)))))
            v.Cells(vr, 3) = Decode(5, 5, CStr(a(5))): v.Cells(vr, 4) = Decode(5, 6, CStr(a(6)))
            v.Cells(vr, 5) = names(a(2)): v.Cells(vr, 6) = a(7): v.Cells(vr, 7) = a(8)
            v.Cells(vr, 8) = CLng(a(9)): v.Cells(vr, 9) = StatusText(CStr(a(10)), True)
            If a(10) = "booked" And CDbl(CDate(Decode(5, 4, CStr(a(4))))) + CDbl(Decode(5, 6, CStr(a(6)))) <= CDbl(Now) Then v.Cells(vr, 9) = "実績未確定"
            vr = vr + 1
        End If
    Next
    If vr > 4 Then v.Range("A3:I" & (vr - 1)).Sort Key1:=v.Range("A4"), Order1:=xlAscending, Header:=xlYes
    v.Columns("B").NumberFormat = "yyyy-mm-dd": v.Columns("C:D").NumberFormat = "[h]:mm"
    v.Columns("A:I").AutoFit: v.Columns("E").ColumnWidth = 25
    p.Cells(1, 1) = "入居者一覧"
    SnapshotHeader p, 3, Array("ID", "氏名", "所属", "状態", "最終面会日")
    pr = 4
    For Each a In people
        p.Cells(pr, 1) = CLng(a(1)): p.Cells(pr, 2) = a(2): p.Cells(pr, 3) = a(ResidentAffiliation)
        p.Cells(pr, 4) = StatusText(CStr(a(ResidentStatus)), True)
        If last.Exists(a(1)) Then p.Cells(pr, 5) = CDbl(CDate(last(a(1))))
        pr = pr + 1
    Next
    p.Columns("E").NumberFormat = "yyyy-mm-dd": p.Columns("A:E").AutoFit
    p.Columns("B").ColumnWidth = 25
    ins.Cells(1, 1) = "緊急時の操作手順"
    ins.Cells(3, 1) = "閲覧用です。正本は db 内のCSVです。出力日時を確認してください。"
    ins.Cells(4, 1) = "新規・変更は仮受付。受付日時・氏名・希望日時を別紙に記録。"
    ins.Cells(5, 1) = "実績・取消も記録し、復旧後に正式DBへ照合・反映。"
    ins.Cells(6, 1) = "このファイルの編集内容はDBに反映されません。"
    ins.Columns("A").ColumnWidth = 105
    c.Activate
    tmp = root & "\.calendar-" & stamp & ".xlsx"
    Application.DisplayAlerts = False
    b.SaveAs tmp, xlOpenXMLWorkbook
    b.Close False: Set b = Nothing
    If FileLen(tmp) = 0 Then Err.Raise 5, , "閲覧用XLSXが空です。"
    Set b = Workbooks.Open(Filename:=tmp, UpdateLinks:=0, ReadOnly:=True)
    If b.Worksheets.Count <> 4 Then Err.Raise 5, , "閲覧用XLSXの確認に失敗しました。"
    b.Close False: Set b = Nothing
    FileCopy tmp, daily & "\面会予定.xlsx"
    If MoveFileExW(StrPtr(tmp), StrPtr(root & "\面会予定_最新.xlsx"), 9) = 0 Then Err.Raise 5, , "閲覧用XLSXを置き換えられませんでした。"
    PruneDaily root & "\daily"
    Application.DisplayAlerts = oldAlerts
    ShowBackupStatus "最終 " & Format$(Now, "mm/dd hh:nn")
    lastBackup = Now
    backupPending = False
    ReleaseDbLock
    Exit Sub
Failed:
    reason = Err.Description
    On Error Resume Next
    ReleaseDbLock
    If Not b Is Nothing Then b.Close False
    If Len(tmp) > 0 Then Kill tmp
    Application.DisplayAlerts = oldAlerts
    ShowBackupStatus "更新失敗"
    MsgBox "バックアップ更新失敗。直前のCSV保存結果とは別です: " & reason, vbExclamation
End Sub

Public Sub ShowToday()
    If Not loaded Then
        MsgBox "DBを読み込んでください。", vbExclamation
        Exit Sub
    End If
    If ActiveSheet.Name = W(9).Name Then
        RenderToday
    Else
        ' The sheet-activation event owns the refresh, like direct tab clicks.
        W(9).Activate
        If Not Application.EnableEvents Then RenderToday
    End If
End Sub

Public Sub TodayActivated()
    If loaded Then RenderToday
End Sub

Private Sub RenderToday()
    Dim visitors As Long, arrived As Long, missing As Long, absent As Long
    Dim sh As Worksheet, r As Long, dest As Long, x As Variant, a As Variant, hit As Variant
    Dim pending As String, done As String, j As Long, state As String, overdue As Long, current As Long, showPast As Boolean
    On Error GoTo Failed
    If Not loaded Then Err.Raise 5, , "DBを読み込んでください。"
    Set sh = W(9)
    If todayTouched Is Nothing Then Set todayTouched = CreateObject("Scripting.Dictionary")
    sh.Range("A8:K3007").ClearContents
    sh.Range("A8:K3007").Font.Color = RGB(32, 32, 32)
    Application.Calculate
    x = W(5).Range("A8:R" & LastRow(5)).Value2
    dest = 8
    For r = 1 To UBound(x, 1)
        If x(r, 1) <> "" Then
            showPast = x(r, 4) < CDbl(Date) And (x(r, 10) = "予約済み" Or (todayTouched.Exists(CStr(x(r, 1))) And (x(r, 10) = "実施済み" Or x(r, 10) = "来訪なし")))
            If (x(r, 4) = CDbl(Date) And (x(r, 10) = "予約済み" Or x(r, 10) = "実施済み" Or x(r, 10) = "来訪なし")) Or showPast Then
                hit = Application.Match(x(r, 2), W(2).Range("A8:A507"), 0)
                If IsError(hit) Then Err.Raise 5, , "入居者が見つかりません。"
                state = x(r, 18)
                pending = "○ 未": done = "○ 済"
                If x(r, 10) = "予約済み" Then pending = "● 未"
                If x(r, 10) = "実施済み" Then done = "● 済"
                If x(r, 10) = "来訪なし" Then done = "—"
                a = Array(x(r, 1), x(r, 4), x(r, 5), x(r, 6), W(2).Cells(hit + 7, 2).Value2, x(r, 7), x(r, 8), x(r, 9), state, pending, done)
                For j = 0 To 10: sh.Cells(dest, j + 1).Value2 = a(j): Next
                If showPast Then
                    If state = "実績未確定" Then overdue = overdue + 1
                Else
                    current = current + 1
                    visitors = visitors + CLng(x(r, 9))
                    If state = "実績未確定" Then missing = missing + 1
                    If state = "実施済み" Then arrived = arrived + 1
                    If state = "来訪なし" Then absent = absent + 1
                End If
                dest = dest + 1
            End If
        End If
    Next
    If dest > 8 Then sh.Range("A7:K" & (dest - 1)).Sort Key1:=sh.Range("A8"), Order1:=xlAscending, Header:=xlYes
    For r = 8 To dest - 1
        state = sh.Cells(r, 9).Value2
        If state = "実績未確定" Then sh.Range(sh.Cells(r, 2), sh.Cells(r, 9)).Font.Color = RGB(176, 90, 19)
        If state = "実施済み" Or state = "来訪なし" Then sh.Range(sh.Cells(r, 2), sh.Cells(r, 9)).Font.Color = RGB(128, 128, 128)
    Next
    sh.Range("A4").Value2 = "本日 " & current & "組 / 予定 " & visitors & "名　来訪済 " & arrived & "組　未到着 " & (current - arrived - missing - absent) & "組　要確認 " & missing & "組　来訪なし " & absent & "組"
    sh.Range("A6").Value2 = "前日以前の未確定 " & overdue & "組（一覧の先頭）"
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
Private Sub DirectStatus(ByVal target As String, Optional ByVal row As Long = 0)
    Dim rid As String
    On Error GoTo Failed
    GuardWrite: CheckSaved
    If ActiveSheet.Name <> W(9).Name Then Err.Raise 5, , "本日の予定を開いてください。"
    If row = 0 Then
        If Selection.Rows.Count <> 1 Then Err.Raise 5, , "予約行を1行選択してください。"
        row = ActiveCell.Row
    End If
    If row < 8 Or row > 3007 Then Err.Raise 5, , "予約行を選択してください。"
    rid = VisitId(W(9).Cells(row, 1).Value2)
    If ChangeVisitStatus(rid, target, 0, True) Then
        If todayTouched Is Nothing Then Set todayTouched = CreateObject("Scripting.Dictionary")
        todayTouched(CStr(rid)) = True
        RefreshNext
        ShowToday
    End If
    Exit Sub
Failed:
    If Err.Description = ConflictMessage Then
        OfferReloadAfterConflict
        If loaded Then ShowToday
    Else
        MsgBox Err.Description, vbExclamation
    End If
End Sub
Public Sub TodayChoose(ByVal row As Long, ByVal col As Long)
    If col = 10 Then DirectStatus "予約済み", row
    If col = 11 Then DirectStatus "実施済み", row
End Sub
Public Sub TodayCompleted()
    DirectStatus "実施済み"
End Sub
Public Sub TodayPending()
    DirectStatus "予約済み"
End Sub
Public Sub TodayNoShow()
    DirectStatus "来訪なし"
End Sub


Private Function LockDir() As String
    LockDir = ThisWorkbook.Path & "\db\.visit-write-lock"
End Function
Private Function LockBusyMessage() As String
    Dim owner As String
    On Error Resume Next
    owner = Trim$(Replace(Replace(ReadText(LockDir & "\owner.txt"), vbCr, ""), vbLf, ""))
    On Error GoTo 0
    LockBusyMessage = "DBが使用中です" & IIf(Len(owner) > 0, "（使用中: " & owner & "）", "") & "。しばらく待って再度操作してください。続く場合は、その端末が操作中でないことを確認してから管理者がロックを確認してください。"
End Function
Private Sub AcquireDbLock()
    If lockDepth = 0 Then
        On Error GoTo Busy
        MkDir LockDir
        On Error Resume Next
        ' Who holds the lock, shown to other PCs while it is held.
        WriteText LockDir & "\owner.txt", Environ$("COMPUTERNAME") & " / " & Environ$("USERNAME") & " / " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        On Error GoTo 0
    End If
    lockDepth = lockDepth + 1
    Exit Sub
Busy:
    Err.Raise 5, , LockBusyMessage()
End Sub
Private Sub ReleaseDbLock()
    If lockDepth <= 0 Then Exit Sub
    lockDepth = lockDepth - 1
    If lockDepth = 0 Then
        On Error Resume Next
        If Len(Dir(LockDir & "\owner.txt")) > 0 Then Kill LockDir & "\owner.txt"
        Err.Clear
        RmDir LockDir
        If Err.Number <> 0 Then MsgBox "DBロック解除失敗。管理者へ連絡してください。", vbExclamation
    End If
End Sub

Private Sub BackupIfStale()
    If lastBackup > 0 And Now - lastBackup < BackupIntervalMinutes / 1440# Then
        backupPending = True
        ShowBackupStatus Format$(lastBackup, "mm/dd hh:nn") & " 未反映"
        ScheduleBackup
    Else
        BackupNow
    End If
End Sub
Private Sub ScheduleBackup()
    If backupScheduled > 0 Then Exit Sub
    backupScheduled = lastBackup + BackupIntervalMinutes / 1440#
    On Error Resume Next
    Application.OnTime backupScheduled, "'" & ThisWorkbook.Name & "'!PendingBackup"
    If Err.Number <> 0 Then backupScheduled = 0
End Sub
Public Sub PendingBackup()
    backupScheduled = 0
    If backupPending Then BackupNow
End Sub
' Called from Workbook_BeforeClose so a pending timer does not reopen the workbook.
Public Sub CancelScheduledBackup()
    If backupScheduled = 0 Then Exit Sub
    On Error Resume Next
    Application.OnTime backupScheduled, "'" & ThisWorkbook.Name & "'!PendingBackup", , False
    backupScheduled = 0
End Sub

Private Sub OfferReloadAfterConflict()
    Dim who As Variant, draft(0 To 5) As Variant, addrs As Variant, i As Long
    If MsgBox("他の端末でDBが更新されました。最新の内容を読み込み直しますか？" & vbCrLf & "受付で入力中の氏名・希望日時・続柄・人数は残します。予約変更中だった場合は、もう一度「予約を変更」から操作してください。", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    FlushChoices
    addrs = Array(VisitDateCell, SlotCell, StartCell, EndCell, RelationCell, VisitorsCell)
    who = W(8).Range("B4").Value2
    For i = 0 To 5
        draft(i) = W(8).Range(addrs(i)).Value2
    Next
    LoadAll
    If Not loaded Or Len(CStr(who)) = 0 Then Exit Sub
    On Error GoTo Failed
    autoBusy = True
    W(8).Range("B4").Value2 = who
    ResetNameInput
    For i = 0 To 5
        If Len(CStr(draft(i))) > 0 Then W(8).Range(addrs(i)).Value2 = draft(i)
    Next
    RefreshNext
    autoBusy = False
    MsgBox "最新の内容を読み込みました。判定を確認してから、もう一度確定してください。", vbInformation
    Exit Sub
Failed:
    autoBusy = False
    MsgBox Err.Description, vbExclamation
End Sub
Private Sub ClearChange()
    W(8).Range(ChangeIdCell).Value2 = ""
    W(8).Range("X6").Value2 = ""
End Sub
Public Sub StartChange()
    Dim rid As String, hit As Variant, r As Long
    On Error GoTo Failed
    GuardWrite: CheckSaved: GuardSelection
    If Len(CStr(W(8).Range(ChangeIdCell).Value2)) > 0 Then
        autoBusy = True
        ClearChange: ClearDraft: RefreshNext
        autoBusy = False
        Exit Sub
    End If
    If Val(W(1).Range("F7").Value2) > 0 And W(1).Range("H6").Value2 <> "看取り" Then Err.Raise 5, , "過去の面会の実績が未確定です。「本日の予定」で済または来訪なしを記録してから変更してください。"
    rid = VisitId(W(1).Range("B13").Value2)
    hit = Application.Match(rid, W(5).Range("A8:A" & LastRow(5)), 0)
    If IsError(hit) Then Err.Raise 5, , "予約を選択してください。"
    r = CLng(hit) + 7
    If W(5).Cells(r, 2).Value2 <> W(1).Range("L6").Value2 Or W(5).Cells(r, 10).Value2 <> "予約済み" Or W(5).Cells(r, 4).Value2 < CDbl(Date) Then Err.Raise 5, , "未来予約を選択してください。"
    autoBusy = True
    W(8).Range(ChangeIdCell).Value2 = rid
    W(8).Range("X6").Value2 = "変更前 " & Format(W(5).Cells(r, 4), "mm/dd") & " " & Format(W(5).Cells(r, 5), "hh:mm") & "～" & Format(W(5).Cells(r, 6), "hh:mm") & " " & W(5).Cells(r, 8) & " " & W(5).Cells(r, 9) & "名"
    ClearDraft
    W(8).Range(VisitDateCell).Value2 = W(5).Cells(r, 4).Value2
    RefreshNext
    If W(8).Range(VisitDateCell).Value2 = W(5).Cells(r, 4).Value2 Then
        If W(1).Range("H6").Value2 = "看取り" Then
            W(8).Range(StartCell).Value2 = W(5).Cells(r, 5).Value2
            W(8).Range(EndCell).Value2 = W(5).Cells(r, 6).Value2
        Else
            Dim i As Long
            For i = 40 To 239
                If W(1).Cells(i, 2).Value2 = W(5).Cells(r, 5).Value2 And W(1).Cells(i, 3).Value2 = W(5).Cells(r, 6).Value2 Then
                    W(8).Range(SlotCell).Value2 = W(8).Cells(i, 23).Value2
                    Exit For
                End If
            Next
        End If
    End If
    W(8).Range(RelationCell).Value2 = W(5).Cells(r, 8).Value2
    W(8).Range(VisitorsCell).Value2 = W(5).Cells(r, 9).Value2
    RefreshUI
    autoBusy = False
    Exit Sub
Failed:
    autoBusy = False
    MsgBox Err.Description, vbExclamation
End Sub
Private Function WarnSettings(ByVal n As Long) As Boolean
    Dim r As Long, hit As Variant, status As String, reason As String, cnt As Long
    For r = 8 To LastRow(5)
        If W(5).Cells(r, 10).Value2 = "予約済み" And W(5).Cells(r, 4).Value2 >= CDbl(Date) Then
            If n = 2 Then
                hit = Application.Match(W(5).Cells(r, 2).Value2, W(2).Range("A8:A507"), 0)
                If IsError(hit) Then
                    cnt = cnt + 1
                Else
                    status = W(2).Cells(hit + 7, ResidentStatus).Value2
                    If (status <> "通常" And status <> "看取り") Or W(2).Cells(hit + 7, ResidentAffiliation).Value2 <> W(5).Cells(r, 7).Value2 Then cnt = cnt + 1
                End If
            Else
                cnt = cnt + 1
            End If
        End If
    Next
    WarnSettings = True
    If cnt > 0 Then WarnSettings = (MsgBox("影響確認が必要な既存予約 " & cnt & " 件。自動取消は行いません。保存しますか？", vbYesNo + vbDefaultButton2) = vbYes)
End Function

Private Sub PruneDaily(ByVal path As String)
    ' Keep latest successful snapshot per day, 30 days. Never touch unrelated folders.
    On Error GoTo Warn
    Dim fs As Object, folder As Object, days As Object, key As Variant, f As Object, drop As New Collection
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set days = CreateObject("Scripting.Dictionary")
    Set folder = fs.GetFolder(path)
    For Each f In folder.SubFolders
        ' Incomplete folders (no XLSX) are kept for inspection for 30 days.
        If f.Name Like "########_######_#*" And Not fs.FileExists(f.Path & "\面会予定.xlsx") Then
            If Left$(f.Name, 8) < Format$(Date - 29, "yyyymmdd") Then drop.Add f.Path
        End If
        If f.Name Like "########_######_#*" And fs.FileExists(f.Path & "\面会予定.xlsx") Then
            key = Left$(f.Name, 8)
            If Not days.Exists(key) Then
                days.Add key, f.Path
            ElseIf f.Path > days(key) Then
                drop.Add days(key)
                days(key) = f.Path
            Else
                drop.Add f.Path
            End If
        End If
    Next
    For Each key In days.Keys
        If CStr(key) < Format$(Date - 29, "yyyymmdd") Then drop.Add days(key)
    Next
    For Each key In drop
        fs.DeleteFolder CStr(key), True
    Next
    Exit Sub
Warn:
    Debug.Print "Snapshot retention warning: " & Err.Description
End Sub

Private Sub PruneGenerations(ByVal path As String, ByVal csvName As String)
    ' Only this CSV's .bak copies; recent ones all stay, older ones keep the newest per month.
    On Error GoTo Warn
    Dim fs As Object, f As Object, months As Object, drop As New Collection, stamp As String, key As String, cutoff As String, item As Variant
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set months = CreateObject("Scripting.Dictionary")
    cutoff = Format$(Date - GenerationDays, "yyyymmdd")
    For Each f In fs.GetFolder(path).Files
        If Left$(f.Name, Len(csvName) + 1) = csvName & "." And InStr(f.Name, ".bak") > 0 Then
            stamp = Mid$(f.Name, Len(csvName) + 2, 8)
            If stamp Like "########" And stamp < cutoff Then
                key = Left$(stamp, 6)
                If Not months.Exists(key) Then
                    months.Add key, f.Name
                ElseIf f.Name > months(key) Then
                    drop.Add path & "\" & months(key)
                    months(key) = f.Name
                Else
                    drop.Add f.Path
                End If
            End If
        End If
    Next
    For Each item In drop
        fs.DeleteFile CStr(item), True
    Next
    Exit Sub
Warn:
    Debug.Print "Backup generation retention warning: " & Err.Description
End Sub
