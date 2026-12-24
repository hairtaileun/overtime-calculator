Option Explicit
Private v33LedgerState As Variant
Private v33LedgerValues As Variant
Private v33LedgerRows As Long
Private v33MonthStates As Object
Private v33MonthValues As Object
Private v33CfgState As Variant
Private v33Pending As Object
Private v33SummaryPending As Boolean
Private Function V33Text(ByVal v As Variant) As String
    If IsError(v) Then
        V33Text = "#ERROR#"
    ElseIf IsEmpty(v) Or IsNull(v) Then
        V33Text = ""
    Else
        V33Text = CStr(v)
    End If
End Function

Private Function V33Same(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then
        V33Same = IsError(a) And IsError(b)
    Else
        V33Same = (StrComp(V33Text(a), V33Text(b), vbBinaryCompare) = 0)
    End If
End Function

Private Function V33NameValid(ByVal v As Variant) As Boolean
    Dim s As String
    If IsError(v) Then Exit Function
    s = V33Text(v)
    If Len(s) = 0 Then V33NameValid = True: Exit Function
    V33NameValid = (Len(s) <= 255 And Len(V33TrimName(s)) > 0)
End Function

Public Sub V33CaptureVendors()
    Dim sh As Worksheet
    Set sh = Me.Worksheets("급량")
    v33LedgerRows = sh.ListObjects("V33Ledger").Range.Rows.Count
    v33LedgerState = V33TypedSnapshot(sh.Range("A2:Q" & v33LedgerRows))
    v33LedgerValues = sh.Range("A2:Q" & v33LedgerRows).Value2
    V33RefreshVendorOptions sh
End Sub

Public Sub V33CaptureMonths()
    Dim m As Long, sh As Worksheet
    Set v33MonthStates = CreateObject("Scripting.Dictionary")
    Set v33MonthValues = CreateObject("Scripting.Dictionary")
    For m = 1 To 12
        Set sh = Me.Worksheets(CStr(m) & "월")
        V33CaptureMonth sh, V33LastRow(sh)
    Next m
End Sub

Private Sub V33CaptureMonth(ByVal sh As Worksheet, ByVal lastRow As Long)
    If v33MonthStates Is Nothing Then Set v33MonthStates = CreateObject("Scripting.Dictionary")
    If v33MonthValues Is Nothing Then Set v33MonthValues = CreateObject("Scripting.Dictionary")
    If Not V33DatesCanonical(sh, V33FixedMonth(sh)) Then Exit Sub
    If Not V33LayoutIntact(sh, V33FixedMonth(sh)) Then Exit Sub
    v33MonthStates(sh.name) = V33TypedSnapshot(sh.Range("A2:K" & lastRow))
    v33MonthValues(sh.name) = sh.Range("A2:K" & lastRow).Value2
End Sub

Public Sub V33CaptureSettings()
    v33CfgState = V33TypedSnapshot(Me.Worksheets("설정").Range("B1:B12"))
End Sub

Private Sub V33InputError(ByVal msg As String)
    ' A visible Excel session gets a blocking error dialog. Headless native
    ' regression still performs the exact same rollback without modal deadlock.
    If Application.Visible Then MsgBox msg, vbExclamation + vbOKOnly, "입력 오류"
End Sub

Private Function V33NumericValue(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            V33NumericValue = True
    End Select
End Function

Private Function V33Minute(ByVal v As Variant) As Boolean
    If Not V33NumericValue(v) Then Exit Function
    If v < 0 Or v >= 1 Then Exit Function
    V33Minute = (Abs(CDbl(v) * 1440 - Round(CDbl(v) * 1440, 0)) < 0.0000001)
End Function

Private Function V33Blank(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    V33Blank = (Len(V33Text(v)) = 0)
End Function

Private Function V33NumberRange(ByVal v As Variant, ByVal lo As Double, ByVal hi As Double, ByVal whole As Boolean) As Boolean
    If Not V33NumericValue(v) Then Exit Function
    If v < lo Or v > hi Then Exit Function
    If whole Then If v <> Fix(v) Then Exit Function
    V33NumberRange = True
End Function

Private Function V33CheckSettings(ByVal sh As Worksheet, ByVal hit As Range) As String
    Dim y As Variant, b As Variant, r As Long, active As Boolean, c As Range
    For Each c In sh.Range("B1:B12").Cells
        active = True
        If c.Row = 8 Then active = V33Text(sh.Range("B11").Value2) <> "아니오" Or Not Application.Intersect(hit, c) Is Nothing
        If c.Row = 9 Then active = V33Text(sh.Range("B10").Value2) <> "아니오" Or Not Application.Intersect(hit, c) Is Nothing
        If active And c.HasFormula Then V33CheckSettings = "설정에는 수식이 아닌 값을 입력하세요.": Exit Function
    Next c
    y = sh.Range("B1").Value2
    If Not V33NumberRange(y, 1901, 9998, True) Then V33CheckSettings = "기준년도는 1901~9998 정수로 입력하세요.": Exit Function
    If Not V33NumberRange(sh.Range("B2").Value2, 0, 24, True) Then V33CheckSettings = "일일상한은 0~24 정수 시간으로 입력하세요.": Exit Function
    If Not V33NumberRange(sh.Range("B3").Value2, 0, 744, True) Then V33CheckSettings = "월상한은 0~744 정수 시간으로 입력하세요.": Exit Function
    If Not V33Minute(sh.Range("B4").Value2) Or Not V33Minute(sh.Range("B5").Value2) Then V33CheckSettings = "인정 시작·종료시간은 HH:MM으로 입력하세요.": Exit Function
    If sh.Range("B4").Value2 >= sh.Range("B5").Value2 Then V33CheckSettings = "인정 종료시간은 시작시간보다 늦어야 합니다.": Exit Function
    For r = 6 To 12
        b = sh.Cells(r, 2).Value2
        Select Case r
            Case 6, 10, 11, 12
                If V33Text(b) <> "예" And V33Text(b) <> "아니오" Then V33CheckSettings = "예 또는 아니오를 선택하세요.": Exit Function
            Case 7
                If Not V33NumberRange(b, 0, 2147483647, True) Then V33CheckSettings = "월급량상한은 0 이상의 정수로 입력하세요.": Exit Function
            Case 8
                If V33Text(sh.Range("B11").Value2) <> "아니오" Or Not Application.Intersect(hit, sh.Cells(8, 2)) Is Nothing Then
                    If Not V33NumberRange(b, 0, 2208, True) Then V33CheckSettings = "분기초근상한은 0~2208 정수 시간으로 입력하세요.": Exit Function
                End If
            Case 9
                If V33Text(sh.Range("B10").Value2) <> "아니오" Or Not Application.Intersect(hit, sh.Cells(9, 2)) Is Nothing Then
                    If Not V33NumberRange(b, 0, 2147483647, True) Then V33CheckSettings = "분기급량상한은 0 이상의 정수로 입력하세요.": Exit Function
                End If
        End Select
    Next r
End Function

Private Function V33CheckMonth(ByVal sh As Worksheet, ByVal r As Long, ByVal m As Long) As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant, e As Variant, j As Variant, k As Variant, v As Range, matches As Long, vendors As Variant, i As Long
    a = sh.Cells(r, 1).Value2: b = sh.Cells(r, 2).Value2
    c = sh.Cells(r, 3).Value2: d = sh.Cells(r, 4).Value2: e = sh.Cells(r, 5).Value2
    j = sh.Cells(r, 10).Value2: k = sh.Cells(r, 11).Value2
    For Each v In sh.Range("B" & r & ":D" & r & ",I" & r & ":K" & r)
        If v.HasFormula Then V33CheckMonth = "입력 칸에는 참조 수식이 아닌 값을 입력하세요.": Exit Function
    Next v
    If sh.Cells(r, 5).HasFormula Then
        If CStr(sh.Cells(r, 5).Formula) <> "=IF($B" & r & "=""평일"",TIME(1,0,0),0)" Then V33CheckMonth = "제외시간은 기존 기본 수식 또는 직접 입력한 시간만 허용됩니다.": Exit Function
    End If
    If V33Blank(a) Then
        If Not V33Blank(b) Or Not V33Blank(c) Or Not V33Blank(d) Or Not V33Blank(sh.Cells(r, 9).Value2) Or Not V33Blank(j) Or Not V33Blank(k) Or Not sh.Cells(r, 5).HasFormula Or Not V33Same(e, 0) Then V33CheckMonth = "존재하지 않는 날짜에는 입력할 수 없습니다."
        Exit Function
    End If
    If Not V33NumericValue(a) Then V33CheckMonth = "날짜는 직접 변경할 수 없습니다.": Exit Function
    If a <> Fix(a) Or Year(CDate(a)) <> V33GeneratedYearValue() Or month(CDate(a)) <> m Or Day(CDate(a)) <> r - 1 Then V33CheckMonth = "날짜가 기준년도·월과 일치하지 않습니다.": Exit Function
    If V33Text(b) <> "평일" And V33Text(b) <> "휴일" Then V33CheckMonth = "평일 또는 휴일을 선택하세요.": Exit Function
    If Not V33Blank(c) Then If Not V33Minute(c) Then V33CheckMonth = "출근시간은 00:00~23:59의 HH:MM으로 입력하세요. 초는 허용되지 않습니다.": Exit Function
    If Not V33Blank(d) Then If Not V33Minute(d) Then V33CheckMonth = "퇴근시간은 00:00~23:59의 HH:MM으로 입력하세요. 초는 허용되지 않습니다.": Exit Function
    If Not V33Blank(c) And Not V33Blank(d) Then
        If d <= c Then V33CheckMonth = "퇴근시간은 출근시간보다 늦어야 합니다.": Exit Function
    End If
    If Not V33Minute(e) Then V33CheckMonth = "제외시간은 00:00~23:59의 HH:MM으로 입력하세요.": Exit Function
    If IsError(sh.Cells(r, 9).Value2) Then V33CheckMonth = "비고에 Excel 오류값을 입력할 수 없습니다.": Exit Function
    If Not V33Blank(j) Then
        If Not V33NameValid(j) Then V33CheckMonth = "등록된 사용처를 선택하세요.": Exit Function
        vendors = Me.Worksheets("급량").ListObjects("V33Ledger").ListColumns(1).DataBodyRange.Value2
        For i = 1 To UBound(vendors, 1)
            If StrComp(V33Text(vendors(i, 1)), V33Text(j), vbTextCompare) = 0 Then matches = matches + 1
        Next i
        If matches <> 1 Then V33CheckMonth = "급량 장부에 등록된 사용처를 선택하세요.": Exit Function
    End If
    If Not V33Blank(k) Then
        If V33Blank(j) Then V33CheckMonth = "사용처를 먼저 선택하세요.": Exit Function
        If Not V33NumericValue(k) Then V33CheckMonth = "사용금액은 0 이상의 숫자로 입력하세요.": Exit Function
        If k < 0 Or k <> Fix(k) Then V33CheckMonth = "사용금액은 0 이상의 정수로 입력하세요.": Exit Function
    End If
End Function
Private Sub Workbook_SheetChange(ByVal sh As Object, ByVal Target As Range)
    Dim hit As Range, c As Range, area As Range, lastRow As Long, m As Long
    Dim prior As Boolean, n As Long, msg As String, old As Variant, checked As Object, switchesChanged As Boolean
    prior = Application.EnableEvents
    On Error GoTo Failed
    V33FlushPending
    If sh.name = "설정" Then
        Set hit = Application.Intersect(Target, sh.Range("B1:B12,B16"))
        If hit Is Nothing Then Exit Sub
        If IsEmpty(v33CfgState) Then V33CaptureSettings
        Application.EnableEvents = False
        If Not Application.Intersect(hit, sh.Range("B16")) Is Nothing Then
            If IsError(sh.Range("B16").Formula) Then
                sh.Range("B16").Formula = "=V33GeneratedYear"
            ElseIf CStr(sh.Range("B16").Formula) <> "=V33GeneratedYear" Then
                sh.Range("B16").Formula = "=V33GeneratedYear"
            End If
        End If
        msg = V33CheckSettings(sh, hit)
        If Len(msg) > 0 Then
            Set area = Application.Intersect(hit, sh.Range("B1:B12"))
            If Not area Is Nothing Then
                For Each c In area
                    c.Formula2 = v33CfgState(c.Row, 1)
                Next c
            End If
            V33CheckAppearance sh, hit
            Application.EnableEvents = prior
            V33InputError msg
            Exit Sub
        End If
        switchesChanged = Not V33Same(v33CfgState(10, 1), V33TypedCell(sh.Range("B10"))) Or Not V33Same(v33CfgState(11, 1), V33TypedCell(sh.Range("B11")))
        For Each c In hit.Cells
            If c.Row <= 12 Then v33CfgState(c.Row, 1) = V33TypedCell(c)
        Next c
        V33CheckAppearance sh, hit
        If switchesChanged Then
            v33SummaryPending = True
            V33FlushPending
        End If
    ElseIf sh.name = "급량" Then
        Set hit = Application.Intersect(Target, sh.Range("A2:Q1048576"))
        If hit Is Nothing Then Exit Sub
        Application.EnableEvents = False
        If Not V33FastLedger(sh, hit) Then V33UpdateVendors sh, hit
    Else
        m = V33FixedMonth(sh)
        If m = 0 Then Exit Sub
        lastRow = V33FixedLast(m)
        If Not Application.Intersect(Target, sh.Range("A1:A" & lastRow & ",K1,E" & (lastRow + 1) & ":G" & (lastRow + 4))) Is Nothing Then
            If Not V33CheckFixedCalendar(sh, True) Then Exit Sub
        End If
        Set hit = Application.Intersect(Target, sh.Range("B2:E" & lastRow & ",I2:K" & lastRow))
        If hit Is Nothing Then Exit Sub
        Application.EnableEvents = False
        If v33MonthValues Is Nothing Then V33CaptureMonths
        If Not v33MonthValues.Exists(sh.name) Then Err.Raise 5, , "기존 날짜 기록을 확인할 수 없습니다."
        old = v33MonthValues(sh.name)
        Set checked = CreateObject("Scripting.Dictionary")
        For Each c In hit.Cells
            If c.Column = 2 Then
                If Not V33Same(old(c.Row - 1, 2), c.Value2) Then
                    If Application.Intersect(Target, sh.Cells(c.Row, 5)) Is Nothing Then V33Reset sh, c.Row
                End If
            ElseIf c.Column = 5 Then
                If c.HasFormula Then c.Calculate
            End If
            If Not checked.Exists(CStr(c.Row)) Then checked.Add CStr(c.Row), c.Row
        Next c
        ' Excel raises Change before updating dependent formulas. Calculate only the
        ' affected default exclusion when its weekday/holiday input changed.
        For Each c In hit.Cells
            If c.Column = 2 Then
                If Not V33Same(old(c.Row - 1, 2), c.Value2) Then
                    If sh.Cells(c.Row, 5).HasFormula Then sh.Cells(c.Row, 5).Calculate
                End If
            End If
        Next c
        Dim rowKey As Variant
        For Each rowKey In checked.Keys
            msg = V33CheckMonth(sh, CLng(rowKey), m)
            If Len(msg) > 0 Then
                msg = sh.name & " " & rowKey & "행: " & msg
                GoTo RejectMonth
            End If
        Next rowKey
        V33CaptureMonthInputs sh, hit
        V33CheckAppearance sh, hit
    End If
    Application.EnableEvents = prior
    Exit Sub
RejectMonth:
    V33RestoreMonthInputs sh, Target, lastRow
    V33CheckAppearance sh, hit
    Application.EnableEvents = prior
    V33InputError msg
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    Application.EnableEvents = prior
    Err.Raise n, "Workbook_SheetChange", msg
End Sub

Private Function V33CheckFixedCalendar(ByVal sh As Worksheet, ByVal notice As Boolean) As Boolean
    Dim m As Long, prior As Boolean
    m = V33FixedMonth(sh)
    If m = 0 Then V33CheckFixedCalendar = True: Exit Function
    If Not V33LayoutIntact(sh, m) Then
        If notice Then V33InputError sh.name & ": 고정 달력의 행 구조가 변경되었습니다. 저장하지 말고 변경을 취소하세요."
        Exit Function
    End If
    If V33DatesCanonical(sh, m) Then V33CheckFixedCalendar = True: Exit Function
    If Not v33MonthStates Is Nothing Then
        If v33MonthStates.Exists(sh.name) Then
            prior = Application.EnableEvents
            On Error GoTo Failed
            Application.EnableEvents = False
            sh.Range("A2:K" & V33FixedLast(m)).Formula2 = v33MonthStates(sh.name)
            V33MonthPresentation sh, V33FixedLast(m)

            V33CaptureMonth sh, V33FixedLast(m)
            Application.EnableEvents = prior
            If notice Then V33InputError sh.name & ": 날짜 순서는 고정입니다. 정렬 또는 날짜 변경을 복원했습니다."
            Exit Function
        End If
    End If
    If notice Then V33InputError sh.name & ": 날짜가 기준년도와 일치하지 않습니다. 저장하지 마세요."
    Exit Function
Failed:
    Application.EnableEvents = prior
    If notice Then V33InputError sh.name & ": 날짜 복원에 실패했습니다. 저장하지 마세요."
End Function

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Dim sh As Worksheet, m As Long
    V33SaveGuardMessage = "started"
    On Error GoTo Failed
    V33FlushPending True
    For m = 1 To 12
        Set sh = Me.Worksheets(CStr(m) & "월")
        V33SaveGuardMessage = sh.name & ": calendar"
        If Not V33CheckFixedCalendar(sh, True) Then Cancel = True: Exit Sub
        V33SaveGuardMessage = sh.name & ": formulas"
        If V33HasBrokenRefs(sh) Then
            Cancel = True
            V33InputError sh.name & ": 셀 삭제 등으로 수식 참조가 손상되었습니다. 저장하지 말고 변경을 취소하세요."
            Exit Sub
        End If
    Next m
    V33SaveGuardMessage = "ledger/settings formulas"
    If V33HasBrokenRefs(Me.Worksheets("급량")) Or V33HasBrokenRefs(Me.Worksheets("설정")) Then
        Cancel = True: V33InputError "수식 참조가 손상되었습니다. 저장하지 마세요."
    Else
        V33SaveGuardMessage = "ok"
    End If
    Exit Sub
Failed:
    V33SaveGuardMessage = V33SaveGuardMessage & ": " & Err.Number & " " & Err.Description
    Cancel = True: V33InputError "저장 전 구조 검사에 실패했습니다. 저장을 취소했습니다."
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal sh As Object, ByVal Target As Range)
    V33FlushPending
End Sub

Private Sub Workbook_SheetActivate(ByVal sh As Object)
    Dim m As Long, y As Long, r As Long, verified As Boolean
    m = V33FixedMonth(sh)
    If m = 0 Then Exit Sub
    y = V33GeneratedYearValue()
    r = Day(DateSerial(y, m + 1, 0)) + 1
    If Not V33Same(sh.Range("A2").Value2, CDbl(DateSerial(y, m, 1))) Or Not V33Same(sh.Cells(r, 1).Value2, CDbl(DateSerial(y, m, r - 1))) Then
        verified = V33CheckFixedCalendar(sh, True)
    End If
End Sub

Private Sub Workbook_SheetCalculate(ByVal sh As Object)
    V33FlushPending
End Sub

Private Sub V33CaptureMonthInputs(ByVal sh As Worksheet, ByVal hit As Range)
    Dim state As Variant, values As Variant, c As Range, touched As Range
    state = v33MonthStates(sh.name): values = v33MonthValues(sh.name)
    Set touched = hit
    For Each c In hit.Cells
        If c.Column = 2 Then Set touched = Application.Union(touched, sh.Cells(c.Row, 5))
    Next c
    For Each c In touched.Cells
        state(c.Row - 1, c.Column) = V33TypedCell(c)
        values(c.Row - 1, c.Column) = c.Value2
    Next c
    v33MonthStates(sh.name) = state: v33MonthValues(sh.name) = values
End Sub

Private Function V33FastLedger(ByVal sh As Worksheet, ByVal hit As Range) As Boolean
    Dim t As ListObject, c As Range, v As Variant, names As Variant, r As Long, a As String
    Set t = sh.ListObjects("V33Ledger")
    If v33LedgerRows = 0 Or t.Range.Rows.Count <> v33LedgerRows Then Exit Function
    If Not Application.Intersect(hit, sh.Range("O:P")) Is Nothing Then Exit Function
    If hit.Row + hit.Rows.Count - 1 > v33LedgerRows Then Exit Function
    Dim inside As Range
    Set inside = Application.Intersect(hit, sh.Range("A2:N" & v33LedgerRows & ",Q2:Q" & v33LedgerRows))
    If inside Is Nothing Then Exit Function
    If inside.CountLarge <> hit.CountLarge Then Exit Function
    names = t.ListColumns(1).DataBodyRange.Value2
    For r = 1 To UBound(names, 1)
        If Not V33Same(names(r, 1), v33LedgerValues(r, 1)) Then Exit Function
    Next r
    For Each c In hit.Cells
        v = c.Value2: a = V33Text(names(c.Row - 1, 1))
         ' Table calculated-column autofill may change cells outside Target.
        ' A formula input therefore uses the existing full structural rollback.
        If c.HasFormula Then Exit Function
        If IsError(v) Then GoTo Reject
        If Not V33Blank(v) Then
            If Len(a) = 0 Then GoTo Reject
            If c.Column <> 17 And c.Column <> 1 Then
                If Not V33NumericValue(v) Then GoTo Reject
                If v < 0 Or v <> Fix(v) Then GoTo Reject
            End If
        End If
    Next c
    For Each c In hit.Cells
        v33LedgerState(c.Row - 1, c.Column) = V33TypedCell(c)
        v33LedgerValues(c.Row - 1, c.Column) = c.Value2
    Next c
    V33CheckAppearance sh, hit
    V33FastLedger = True
    Exit Function
Reject:
    For Each c In hit.Cells
        c.Formula2 = v33LedgerState(c.Row - 1, c.Column)
    Next c
    V33CheckAppearance sh, hit
    V33InputError "사용처를 먼저 등록하고 0 이상의 정수 금액을 입력하세요."
    V33FastLedger = True
End Function

Private Sub V33CheckAppearance(ByVal sh As Worksheet, ByVal hit As Range)
    If Not V33AppearanceDamaged(sh, hit) Then Exit Sub
    If v33Pending Is Nothing Then Set v33Pending = CreateObject("Scripting.Dictionary")
    v33Pending(sh.name) = True
    V33FlushPending
End Sub

Public Sub V33FlushPending(Optional ByVal force As Boolean = False)
    Dim key As Variant, sh As Worksheet, prior As Boolean, n As Long, msg As String
    If Not v33SummaryPending Then
        If v33Pending Is Nothing Then Exit Sub
        If v33Pending.Count = 0 Then Exit Sub
    End If
    If Not force And Application.CutCopyMode <> False Then Exit Sub
    prior = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    If Not v33Pending Is Nothing Then
        For Each key In v33Pending.Keys
            Set sh = Me.Worksheets(CStr(key))
            Select Case sh.name
                Case "설정": V33SettingsPresentation sh
                Case "급량": V33LedgerPresentation sh, sh.ListObjects("V33Ledger").Range.Rows.Count
                Case Else: V33MonthPresentation sh, V33LastRow(sh)
            End Select
            v33Pending.Remove key
        Next key
    End If
    If v33SummaryPending Then
        V33FormatCompactSummaries
        v33SummaryPending = False
    End If
    Application.EnableEvents = prior
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    Application.EnableEvents = prior
    Err.Raise n, "V33FlushPending", msg
End Sub

Private Sub V33UpdateVendors(ByVal sh As Worksheet, ByVal hit As Range)
    Dim t As ListObject, oldNames As Object, names As Object, v As Variant, prev As String, cur As String
    Dim nr As Long, r As Long, k As Long, p As Long, m As Long, missing As Long, added As Long
    Dim removedRow As Long, addedRow As Long, moved As Boolean, valid As Boolean, key As Variant
    Dim j As Range, monthSheet As Worksheet, history As Boolean, refs(1 To 12) As Variant
    Dim n As Long, msg As String, started As Boolean, changes As Object
    Set changes = CreateObject("Scripting.Dictionary"): changes.CompareMode = vbTextCompare
    Set t = sh.ListObjects("V33Ledger")
    If v33LedgerRows = 0 Then V33CaptureVendors
    On Error GoTo Failed
    nr = V33LedgerLast(sh)
    If nr < v33LedgerRows Then GoTo Reject
    If nr > 10000 Then GoTo Reject
    If nr > t.Range.Rows.Count Then t.Resize sh.Range("A1:Q" & nr)
    v = sh.Range("A2:Q" & nr).Value2
    Set oldNames = CreateObject("Scripting.Dictionary"): oldNames.CompareMode = vbTextCompare
    Set names = CreateObject("Scripting.Dictionary"): names.CompareMode = vbTextCompare
    For r = 1 To UBound(v33LedgerValues, 1)
        prev = V33Text(v33LedgerValues(r, 1))
        If Len(prev) > 0 Then oldNames(prev) = r
    Next r
    For r = 1 To UBound(v, 1)
        If sh.Cells(r + 1, 1).HasFormula Then GoTo Reject
        If Not V33NameValid(v(r, 1)) Then GoTo Reject
        cur = V33TrimName(V33Text(v(r, 1)))
        If cur <> V33Text(v(r, 1)) Then
            sh.Cells(r + 1, 1).NumberFormat = "@"
            sh.Cells(r + 1, 1).Value2 = cur
            v(r, 1) = cur
        End If
        For k = 2 To 14
            If sh.Cells(r + 1, k).HasFormula Then GoTo Reject
            If Not V33Blank(v(r, k)) Then
                If Len(cur) = 0 Then GoTo Reject
                If Not V33NumericValue(v(r, k)) Then GoTo Reject
                If v(r, k) < 0 Or v(r, k) <> Fix(v(r, k)) Then GoTo Reject
            End If
        Next k
        If sh.Cells(r + 1, 17).HasFormula Then GoTo Reject
        If Not V33Blank(v(r, 17)) Then
            If Len(cur) = 0 Or IsError(v(r, 17)) Then GoTo Reject
        End If
        If Len(cur) > 0 Then
            If names.Exists(cur) Then GoTo Reject
            names.Add cur, r
        End If
    Next r
    For Each key In oldNames.Keys
        If Not names.Exists(key) Then
            missing = missing + 1: removedRow = oldNames(key)
        ElseIf names(key) <> oldNames(key) Then
            moved = True
        End If
    Next key
    For Each key In names.Keys
        If Not oldNames.Exists(key) Then added = added + 1: addedRow = names(key)
    Next key
    If moved Then
        If nr <> v33LedgerRows Then GoTo Reject
        If missing <> 0 Or added <> 0 Then
            ' Excel may not raise SheetChange for a table sort. A subsequent single-cell
            ' rename can be reconciled only when every unchanged name still owns its data.
            If missing <> 1 Or added <> 1 Then GoTo Reject
            If hit.CountLarge <> 1 Or hit.Column <> 1 Or hit.Row <> addedRow + 1 Then GoTo Reject
        End If
        For Each key In oldNames.Keys
            p = oldNames(key)
            If names.Exists(key) Then
                r = names(key)
            Else
                r = addedRow
            End If
            For k = 2 To 14
                If Not V33Same(v33LedgerValues(p, k), v(r, k)) Then
                    If Application.Intersect(hit, sh.Cells(r + 1, k)) Is Nothing Then GoTo Reject
                End If
            Next k
            If Not V33Same(v33LedgerValues(p, 17), v(r, 17)) Then
                If Application.Intersect(hit, sh.Cells(r + 1, 17)) Is Nothing Then GoTo Reject
            End If
        Next key
    End If
    If missing > 1 And added = 0 And Not moved Then
        For Each key In oldNames.Keys
            If Not names.Exists(key) Then
                p = oldNames(key)
                If Application.Intersect(hit, sh.Cells(p + 1, 1)) Is Nothing Then GoTo Reject
                If Len(V33Text(v(p, 1))) <> 0 Then GoTo Reject
                If V33VendorHasHistory(CStr(key), p) Then GoTo Reject
            End If
        Next key
    ElseIf missing > 0 Then
        If missing <> 1 Or added > 1 Then GoTo Reject
        If hit.CountLarge <> 1 Or hit.Column <> 1 Then GoTo Reject
        If added = 1 Then
            If hit.Row <> addedRow + 1 Then GoTo Reject
            If Not moved And addedRow <> removedRow Then GoTo Reject
            r = addedRow
        Else
            If moved Or hit.Row <> removedRow + 1 Then GoTo Reject
            r = removedRow
        End If
        prev = V33Text(v33LedgerValues(removedRow, 1))
        cur = V33Text(v(r, 1))
        For k = 2 To 14
            If Len(V33Text(v33LedgerValues(removedRow, k))) > 0 Then history = True
        Next k
        If Len(V33Text(v33LedgerValues(removedRow, 17))) > 0 Then history = True
        For m = 1 To 12
            Set monthSheet = Me.Worksheets(CStr(m) & "월")
            For Each j In monthSheet.Range("J2:J" & V33LastRow(monthSheet))
                If StrComp(V33Text(j.Value2), prev, vbTextCompare) = 0 Then history = True
            Next j
        Next m
        If Len(cur) = 0 And history Then GoTo Reject
        If Len(cur) > 0 Then
            changes(prev) = cur
        End If
    End If
    For Each key In oldNames.Keys
        If names.Exists(key) Then
            prev = V33Text(v33LedgerValues(oldNames(key), 1))
            cur = V33Text(v(names(key), 1))
            If StrComp(prev, cur, vbBinaryCompare) <> 0 Then changes(prev) = cur
        End If
    Next key
    If changes.Count > 0 Then
        For m = 1 To 12
            Set monthSheet = Me.Worksheets(CStr(m) & "월")
            refs(m) = V33TypedSnapshot(monthSheet.Range("J2:J" & V33LastRow(monthSheet)))
        Next m
        started = True
        For m = 1 To 12
            Set monthSheet = Me.Worksheets(CStr(m) & "월")
            For Each j In monthSheet.Range("J2:J" & V33LastRow(monthSheet))
                prev = V33Text(j.Value2)
                If changes.Exists(prev) Then
                    j.Formula2 = "'" & changes(prev)
                    V33CaptureMonthInputs monthSheet, j
                End If
            Next j
        Next m
    End If
    ' Do not copy a mutable worksheet formula. Generate only new rows/new names.
    For r = 2 To nr
        If r > v33LedgerRows Then
            V33SetLedgerFormula sh, r
        ElseIf Not moved And Len(V33Text(v(r - 1, 1))) > 0 And Len(V33Text(v33LedgerValues(r - 1, 1))) = 0 Then
            V33SetLedgerFormula sh, r
        End If
    Next r
    If nr > v33LedgerRows Then
        If v33Pending Is Nothing Then Set v33Pending = CreateObject("Scripting.Dictionary")
        v33Pending(sh.name) = True
        V33FlushPending
    Else
        V33CheckAppearance sh, hit
    End If
    V33CaptureVendors
    Exit Sub
Reject:
    V33RestoreLedger sh, nr
    V33InputError "사용처·금액 또는 정렬/삭제가 올바르지 않습니다. 기존 장부를 복원했습니다. 사용처 이름과 0 이상의 정수 금액을 직접 입력하세요."
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    If started Then
        For m = 1 To 12
            Set monthSheet = Me.Worksheets(CStr(m) & "월")
            monthSheet.Range("J2:J" & V33LastRow(monthSheet)).Formula2 = refs(m)
            V33CaptureMonth monthSheet, V33LastRow(monthSheet)
        Next m
    End If
    V33RestoreLedger sh, nr
    Err.Raise n, "V33UpdateVendors", msg
End Sub

Private Sub V33RestoreLedger(ByVal sh As Worksheet, ByVal nr As Long)
    Dim t As ListObject
    Set t = sh.ListObjects("V33Ledger")
    If nr > v33LedgerRows Then sh.Range("A" & (v33LedgerRows + 1) & ":Q" & nr).ClearContents
    If t.Range.Rows.Count <> v33LedgerRows Then t.Resize sh.Range("A1:Q" & v33LedgerRows)
    sh.Range("A2:Q" & v33LedgerRows).Formula2 = v33LedgerState
    V33LedgerPresentation sh, v33LedgerRows
    V33CaptureVendors
End Sub

Private Sub V33RestoreMonthInputs(ByVal sh As Worksheet, ByVal Target As Range, ByVal lastRow As Long)
    Dim hit As Range, c As Range, state As Variant, touched As Range
    state = v33MonthStates(sh.name)
    Set hit = Application.Intersect(Target, sh.Range("B2:E" & lastRow & ",I2:K" & lastRow))
    If hit Is Nothing Then Exit Sub
    Set touched = hit
    For Each c In hit.Cells
        If c.Column = 2 Then Set touched = Application.Union(touched, sh.Cells(c.Row, 5))
    Next c
    For Each c In touched.Cells
        c.Formula2 = state(c.Row - 1, c.Column)
    Next c
End Sub

Private Function V33VendorHasHistory(ByVal name As String, ByVal p As Long) As Boolean
    Dim k As Long, m As Long, sh As Worksheet, j As Range
    For k = 2 To 14
        If Not V33Blank(v33LedgerValues(p, k)) Then V33VendorHasHistory = True: Exit Function
    Next k
    If Not V33Blank(v33LedgerValues(p, 17)) Then V33VendorHasHistory = True: Exit Function
    For m = 1 To 12
        Set sh = Me.Worksheets(CStr(m) & "월")
        For Each j In sh.Range("J2:J" & V33LastRow(sh))
            If StrComp(V33Text(j.Value2), name, vbTextCompare) = 0 Then V33VendorHasHistory = True: Exit Function
        Next j
    Next m
End Function






Private Sub Workbook_Open()
    ' Summary layout is persisted; settings changes and regeneration refresh it.
    V33CaptureSettings
    V33CaptureMonths
    V33CaptureVendors

    Dim btn As Shape
    On Error Resume Next
    Set btn = Me.Worksheets("설정").Shapes("btnRegenerate")
    On Error GoTo 0
    If btn Is Nothing Then SetupRegenerateButton
End Sub

Private Function V33LastRow(ByVal sh As Object) As Long
    Dim m As Long
    m = V33FixedMonth(sh)
    If m > 0 Then V33LastRow = V33FixedLast(m)
End Function

Private Sub V33Reset(ByVal sh As Object, ByVal r As Long)
    Dim f As String
    f = "=IF($B" & r & "=""" & ChrW(&HD3C9) & ChrW(&HC77C) & """,TIME(1,0,0),0)"
    If IsError(sh.Cells(r, 5).Formula) Then
        sh.Cells(r, 5).Formula = f
    ElseIf CStr(sh.Cells(r, 5).Formula) <> f Then
        sh.Cells(r, 5).Formula = f
    End If
End Sub

