Private v33LedgerState As Variant
Private v33LedgerValues As Variant
Private v33LedgerRows As Long
Private v33MonthStates As Object
Private v33MonthValues As Object
Private v33CfgState As Variant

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
    V33NameValid = (Len(s) <= 255 And Len(Trim$(Replace(s, ChrW(160), " "))) > 0)
End Function

Public Sub V33CaptureVendors()
    Dim sh As Worksheet
    Set sh = Me.Worksheets("급량")
    v33LedgerRows = sh.ListObjects("V33Ledger").Range.Rows.Count
    v33LedgerState = sh.Range("A2:Q" & v33LedgerRows).Formula2
    v33LedgerValues = sh.Range("A2:Q" & v33LedgerRows).Value2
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
    sh.Range("E2:E" & lastRow).Calculate
    v33MonthStates(sh.Name) = sh.Range("A2:K" & lastRow).Formula
    v33MonthValues(sh.Name) = sh.Range("A2:K" & lastRow).Value2
End Sub

Public Sub V33CaptureSettings()
    v33CfgState = Me.Worksheets("설정").Range("B1:B11").Formula2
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

Private Function V33CheckSettings(ByVal sh As Worksheet) As String
    Dim y As Variant, b As Variant, r As Long
    y = sh.Range("B1").Value2
    If Not V33NumberRange(y, 1901, 9998, True) Then V33CheckSettings = "기준년도는 1901~9998 정수로 입력하세요.": Exit Function
    If Not V33NumberRange(sh.Range("B2").Value2, 0, 24, True) Then V33CheckSettings = "일일상한은 0~24 정수 시간으로 입력하세요.": Exit Function
    If Not V33NumberRange(sh.Range("B3").Value2, 0, 744, True) Then V33CheckSettings = "월상한은 0~744 정수 시간으로 입력하세요.": Exit Function
    If Not V33Minute(sh.Range("B4").Value2) Or Not V33Minute(sh.Range("B5").Value2) Then V33CheckSettings = "인정 시작·종료시간은 HH:MM으로 입력하세요.": Exit Function
    If sh.Range("B4").Value2 >= sh.Range("B5").Value2 Then V33CheckSettings = "인정 종료시간은 시작시간보다 늦어야 합니다.": Exit Function
    For r = 6 To 11
        b = sh.Cells(r, 2).Value2
        Select Case r
            Case 6, 10, 11
                If V33Text(b) <> "예" And V33Text(b) <> "아니오" Then V33CheckSettings = "예 또는 아니오를 선택하세요.": Exit Function
            Case 7
                If Not V33NumberRange(b, 0, 2147483647, True) Then V33CheckSettings = "월급량상한은 0 이상의 정수로 입력하세요.": Exit Function
            Case 8
                If Not V33NumberRange(b, 0, 2208, False) Then V33CheckSettings = "분기초근상한은 0~2208 시간 수치로 입력하세요.": Exit Function
            Case 9
                If Not V33NumberRange(b, 0, 2147483647, True) Then V33CheckSettings = "분기급량상한은 0 이상의 정수로 입력하세요.": Exit Function
        End Select
    Next r
End Function

Private Function V33CheckMonth(ByVal sh As Worksheet, ByVal r As Long, ByVal m As Long) As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant, e As Variant, j As Variant, k As Variant, v As Range, matches As Long
    a = sh.Cells(r, 1).Value2: b = sh.Cells(r, 2).Value2
    c = sh.Cells(r, 3).Value2: d = sh.Cells(r, 4).Value2: e = sh.Cells(r, 5).Value2
    j = sh.Cells(r, 10).Value2: k = sh.Cells(r, 11).Value2
    If V33Blank(a) Then
        If Not V33Blank(b) Or Not V33Blank(c) Or Not V33Blank(d) Or Not V33Blank(sh.Cells(r, 9).Value2) Or Not V33Blank(j) Or Not V33Blank(k) Or Not sh.Cells(r, 5).HasFormula Or Not V33Same(e, 0) Then V33CheckMonth = "존재하지 않는 날짜에는 입력할 수 없습니다."
        Exit Function
    End If
    If Not V33NumericValue(a) Then V33CheckMonth = "날짜는 직접 변경할 수 없습니다.": Exit Function
    If a <> Fix(a) Or Year(CDate(a)) <> V33GeneratedYearValue() Or Month(CDate(a)) <> m Then V33CheckMonth = "날짜가 기준년도·월과 일치하지 않습니다.": Exit Function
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
        For Each v In Me.Worksheets("급량").ListObjects("V33Ledger").ListColumns(1).DataBodyRange
            If StrComp(V33Text(v.Value2), V33Text(j), vbTextCompare) = 0 Then matches = matches + 1
        Next v
        If matches <> 1 Then V33CheckMonth = "급량 장부에 등록된 사용처를 선택하세요.": Exit Function
    End If
    If Not V33Blank(k) Then
        If V33Blank(j) Then V33CheckMonth = "사용처를 먼저 선택하세요.": Exit Function
        If Not V33NumericValue(k) Then V33CheckMonth = "사용금액은 0 이상의 숫자로 입력하세요.": Exit Function
        If k < 0 Then V33CheckMonth = "사용금액은 0 이상의 숫자로 입력하세요.": Exit Function
    End If
End Function

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim hit As Range, c As Range, lastRow As Long, oldYear As Long, y As Variant
    Dim prior As Boolean, n As Long, msg As String, old As Variant, cur As Variant
    Dim r As Long, k As Long, q As Long, key As String, changed As Boolean, valid As Boolean
    Dim byDate As Object, cols As Variant, dateHit As Range, editCell As Range
    prior = Application.EnableEvents
    On Error GoTo Failed
    If Sh.Name = "설정" Then
        Set hit = Application.Intersect(Target, Sh.Range("B1:B11,B15"))
        If hit Is Nothing Then Exit Sub
        If IsEmpty(v33CfgState) Then V33CaptureSettings
        y = Sh.Range("B1").Value2
        oldYear = V33GeneratedYearValue()
        Application.EnableEvents = False
        Sh.Range("B15").Formula = "=V33GeneratedYear"
        msg = V33CheckSettings(Sh)
        If Len(msg) > 0 Then
            Sh.Range("B1:B11").Formula2 = v33CfgState
            Application.EnableEvents = prior
            V33InputError msg
            Exit Sub
        End If
        If CLng(y) <> oldYear Then
            Sh.Range("B1:B11").Formula2 = v33CfgState
            Sh.Range("B1").Value2 = oldYear
            Application.EnableEvents = prior
            If Target.CountLarge <> 1 Then V33InputError "기준년도는 다른 설정과 함께 변경할 수 없습니다.": Exit Sub
            V33RequestReset CLng(y)
        Else
            V33CaptureSettings
            Application.EnableEvents = prior
        End If
        Exit Sub
    ElseIf Sh.Name = "급량" Then
        Set hit = Application.Intersect(Target, Sh.Range("A2:Q1048576"))
        If hit Is Nothing Then Exit Sub
        Application.EnableEvents = False
        V33UpdateVendors Sh, hit
    Else
        lastRow = V33LastRow(Sh)
        If lastRow = 0 Then Exit Sub
        Set hit = Application.Intersect(Target, Sh.Range("A2:K" & lastRow))
        If hit Is Nothing Then Exit Sub
        Application.EnableEvents = False
        If v33MonthValues Is Nothing Then V33CaptureMonths
        If Not v33MonthValues.Exists(Sh.Name) Then V33CaptureMonth Sh, lastRow
        old = v33MonthValues(Sh.Name)
        cur = Sh.Range("A2:K" & lastRow).Value2
        For r = 1 To UBound(cur, 1)
            If Not V33Same(old(r, 1), cur(r, 1)) Then changed = True
        Next r
        If changed Then
            ' Permit only an intact date-row permutation, not a date-only edit/sort.
            valid = True: Set byDate = CreateObject("Scripting.Dictionary")
            Set dateHit = Application.Intersect(Target, Sh.Range("A2:A" & lastRow))
            For r = 1 To UBound(old, 1)
                key = V33Text(old(r, 1))
                If byDate.Exists(key) Then valid = False Else byDate.Add key, r
            Next r
            cols = Array(2, 3, 4, 5, 9, 10, 11)
            For r = 1 To UBound(cur, 1)
                key = V33Text(cur(r, 1))
                If Not byDate.Exists(key) Then
                    valid = False
                Else
                    q = byDate(key): byDate.Remove key
                    For k = LBound(cols) To UBound(cols)
                        If Not V33Same(old(q, cols(k)), cur(r, cols(k))) Then
                            Set editCell = Application.Intersect(Target, Sh.Cells(r + 1, cols(k)))
                            If Not dateHit Is Nothing Or editCell Is Nothing Then valid = False
                        End If
                    Next k
                End If
            Next r
            If Not valid Then
                msg = "날짜와 전체 근무 기록을 함께 정렬해야 합니다."
                GoTo RejectMonth
            ElseIf dateHit Is Nothing Then
                Set hit = Application.Intersect(Target, Sh.Range("B2:B" & lastRow))
                If Not hit Is Nothing Then
                    For Each c In hit.Cells
                        For q = 1 To UBound(old, 1)
                            If V33Same(old(q, 1), cur(c.Row - 1, 1)) Then
                                If Not V33Same(old(q, 2), cur(c.Row - 1, 2)) Then
                                    If Application.Intersect(Target, Sh.Cells(c.Row, 5)) Is Nothing Then V33Reset Sh, c.Row
                                End If
                                Exit For
                            End If
                        Next q
                    Next c
                End If
            End If
            V33CaptureDayTypes
        Else
            Set hit = Application.Intersect(Target, Sh.Range("B2:B" & lastRow))
            If Not hit Is Nothing Then
                For Each c In hit.Cells
                    If Not V33Same(old(c.Row - 1, 2), cur(c.Row - 1, 2)) Then
                        If Application.Intersect(Target, Sh.Cells(c.Row, 5)) Is Nothing Then V33Reset Sh, c.Row
                    End If
                Next c
                V33CaptureDayTypes
            End If
        End If
        Sh.Range("E2:E" & lastRow).Calculate
        Set hit = Application.Intersect(Target, Sh.Range("A2:E" & lastRow & ",I2:K" & lastRow))
        If Not hit Is Nothing Then
            Dim checked As Object, area As Range
            Set checked = CreateObject("Scripting.Dictionary")
            For Each area In hit.Areas
                For Each c In area.Rows
                    If Not checked.Exists(CStr(c.Row)) Then
                        checked.Add CStr(c.Row), True
                        msg = V33CheckMonth(Sh, c.Row, CLng(Replace(Sh.Name, "월", "")))
                        If Len(msg) > 0 Then
                            msg = Sh.Name & " " & c.Row & "행: " & msg
                            GoTo RejectMonth
                        End If
                    End If
                Next c
            Next area
        End If
        V33CaptureMonth Sh, lastRow
    End If
    Application.EnableEvents = prior
    Exit Sub
RejectMonth:
    Sh.Range("A2:K" & lastRow).Formula = v33MonthStates(Sh.Name)
    V33CaptureDayTypes
    V33CaptureMonth Sh, lastRow
    Application.EnableEvents = prior
    V33InputError msg
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    Application.EnableEvents = prior
    Err.Raise n, "Workbook_SheetChange", msg
End Sub

Private Sub V33UpdateVendors(ByVal sh As Worksheet, ByVal hit As Range)
    Dim t As ListObject, oldNames As Object, names As Object, v As Variant, prev As String, cur As String
    Dim nr As Long, r As Long, k As Long, p As Long, m As Long, missing As Long, added As Long
    Dim removedRow As Long, addedRow As Long, moved As Boolean, valid As Boolean, key As Variant
    Dim j As Range, monthSheet As Worksheet, history As Boolean, refs(1 To 12) As Variant
    Dim n As Long, msg As String, started As Boolean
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
        If Not V33NameValid(v(r, 1)) Then GoTo Reject
        cur = V33Text(v(r, 1))
        For k = 2 To 14
            If Not V33Blank(v(r, k)) Then
                If Len(cur) = 0 Then GoTo Reject
                If Not V33NumericValue(v(r, k)) Then GoTo Reject
                If v(r, k) < 0 Then GoTo Reject
            End If
        Next k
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
                    If hit.CountLarge <> 1 Or hit.Column <> k Or hit.Row <> r + 1 Then GoTo Reject
                End If
            Next k
            If Not V33Same(v33LedgerValues(p, 17), v(r, 17)) Then
                If hit.CountLarge <> 1 Or hit.Column <> 17 Or hit.Row <> r + 1 Then GoTo Reject
            End If
        Next key
    End If
    If missing > 0 Then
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
            refs(m) = monthSheet.Range("J2:J" & V33LastRow(monthSheet)).Formula
            For Each j In monthSheet.Range("J2:J" & V33LastRow(monthSheet))
                If StrComp(V33Text(j.Value2), prev, vbTextCompare) = 0 Then history = True
            Next j
        Next m
        If Len(cur) = 0 And history Then GoTo Reject
        If Len(cur) > 0 Then
            started = True
            For m = 1 To 12
                Set monthSheet = Me.Worksheets(CStr(m) & "월")
                For Each j In monthSheet.Range("J2:J" & V33LastRow(monthSheet))
                    If StrComp(V33Text(j.Value2), prev, vbTextCompare) = 0 Then j.Value2 = cur
                Next j
                V33CaptureMonth monthSheet, V33LastRow(monthSheet)
            Next m
        End If
    End If
    ' Do not copy a mutable worksheet formula. Generate only new rows/new names.
    For r = 2 To nr
        If r > v33LedgerRows Then
            V33SetLedgerFormula sh, r
        ElseIf Not moved And Len(V33Text(v(r - 1, 1))) > 0 And Len(V33Text(v33LedgerValues(r - 1, 1))) = 0 Then
            V33SetLedgerFormula sh, r
        End If
    Next r
    V33CaptureVendors
    Exit Sub
Reject:
    V33RestoreLedger sh, nr
    V33InputError "사용처·금액 또는 정렬/삭제가 올바르지 않습니다. 기존 장부를 복원했습니다. 사용처를 먼저 등록하고 0 이상의 금액을 입력하세요."
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    If started Then
        For m = 1 To 12
            Set monthSheet = Me.Worksheets(CStr(m) & "월")
            monthSheet.Range("J2:J" & V33LastRow(monthSheet)).Formula = refs(m)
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
    V33CaptureVendors
End Sub
