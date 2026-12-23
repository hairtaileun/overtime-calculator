Option Explicit

Public V33SaveGuardMessage As String

Public Function V33GetSaveGuardMessage() As String
    V33GetSaveGuardMessage = V33SaveGuardMessage
End Function

Public Function V33FixedLast(ByVal m As Long) As Long
    Select Case m
        Case 2: V33FixedLast = 30
        Case 4, 6, 9, 11: V33FixedLast = 31
        Case Else: V33FixedLast = 32
    End Select
End Function

Public Function V33FixedMonth(ByVal sh As Object) As Long
    Dim m As Long
    For m = 1 To 12
        If sh.Name = CStr(m) & "월" Then V33FixedMonth = m: Exit Function
    Next m
End Function

Public Function V33DatesCanonical(ByVal sh As Worksheet, ByVal m As Long) As Boolean
    Dim r As Long, dt As Date, v As Variant, y As Long
    y = V33GeneratedYearValue()
    For r = 2 To V33FixedLast(m)
        dt = DateSerial(y, m, r - 1)
        v = sh.Cells(r, 1).Value2
        If IsError(v) Then Exit Function
        If Month(dt) <> m Then
            If Len(CStr(v)) > 0 Then Exit Function
        Else
            If Not IsNumeric(v) Then Exit Function
            If CDbl(v) <> CDbl(dt) Then Exit Function
        End If
    Next r
    V33DatesCanonical = True
End Function

Public Function V33LayoutIntact(ByVal sh As Worksheet, ByVal m As Long) As Boolean
    Dim r As Long
    r = V33FixedLast(m) + 1
    On Error GoTo Bad
    If sh.Range("A1").Value2 <> "날짜" Or sh.Range("K1").Value2 <> "사용금액" Then Exit Function
    If sh.Cells(r, 5).Value2 <> "인정초근" Or sh.Cells(r, 7).Value2 <> "인정급량" Then Exit Function
    If sh.Cells(r + 1, 5).Value2 <> "상한미달" Or sh.Cells(r + 2, 5).Value2 <> "상한초과" Then Exit Function
    If sh.Cells(r + 3, 7).Value2 <> "발생급량" Then Exit Function
    V33LayoutIntact = True
Bad:
End Function

Public Function V33HasBrokenRefs(ByVal sh As Worksheet) As Boolean
    Dim formulas As Range, c As Range, f As String
    Dim i As Long, q As String, ch As String
    On Error Resume Next
    Set formulas = sh.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If formulas Is Nothing Then Exit Function
    For Each c In formulas.Cells
        f = CStr(c.Formula2)
        If c.HasFormula And Left$(f, 1) = "=" And InStr(1, f, "#REF!", vbTextCompare) > 0 Then
            q = ""
            For i = 1 To Len(f)
                ch = Mid$(f, i, 1)
                If q <> "" Then
                    If ch = q Then
                        If Mid$(f, i + 1, 1) = q Then
                            i = i + 1
                        Else
                            q = ""
                        End If
                    End If
                ElseIf ch = """" Or ch = "'" Then
                    q = ch
                ElseIf StrComp(Mid$(f, i, 5), "#REF!", vbTextCompare) = 0 Then
                    V33SaveGuardMessage = V33SaveGuardMessage & " " & sh.Name & "!" & c.Address(False, False)
                    V33HasBrokenRefs = True
                    Exit Function
                End If
            Next i
        End If
    Next c
End Function

Public Sub V33AnchorMonth(ByVal sh As Worksheet, ByVal m As Long, ByVal lastRow As Long)
    Dim r As Long, col As Variant, x As Variant, f As String, term As String
    ' Whole-column INDEX retains physical row identity after cutting individual input cells.
    For r = 2 To lastRow
        For Each col In Array("F", "G", "H")
            f = CStr(sh.Range(col & r).Formula2)
            For Each x In Array("A", "B", "C", "D", "E")
                term = "INDEX($" & x & ":$" & x & ",ROW())"
                f = Replace(f, "$" & x & r, term)
                f = Replace(f, x & r, term)
            Next x
            sh.Range(col & r).Formula2 = f
        Next col
    Next r
    f = CStr(sh.Cells(lastRow + 4, 6).Formula2)
    For Each x In Array("A", "B", "C", "D", "E")
        f = Replace(f, x & "2:" & x & lastRow, "V33M" & m & x)
    Next x
    sh.Cells(lastRow + 4, 6).Formula2 = f
End Sub

Public Function V33Whitespace(ByVal n As Long) As Boolean
    V33Whitespace = (n >= 0 And n <= 32) Or n = 160 Or n = 5760 Or (n >= 8192 And n <= 8203) Or n = 8239 Or n = 8287 Or n = 12288 Or n = 65279
End Function

Public Function V33TrimName(ByVal s As String) As String
    Dim a As Long, b As Long
    a = 1: b = Len(s)
    Do While a <= b
        If Not V33Whitespace(AscW(Mid$(s, a, 1)) And &HFFFF&) Then Exit Do
        a = a + 1
    Loop
    Do While b >= a
        If Not V33Whitespace(AscW(Mid$(s, b, 1)) And &HFFFF&) Then Exit Do
        b = b - 1
    Loop
    If b >= a Then V33TrimName = Mid$(s, a, b - a + 1)
End Function

Public Sub V33RefreshVendorOptions(ByVal sh As Worksheet)
    Dim arr As Variant, items() As Variant, i As Long, n As Long, last As Long, old As Long, x As Variant, same As Boolean, referred As Range
    arr = sh.ListObjects("V33Ledger").ListColumns(1).DataBodyRange.Value2
    If Not IsArray(arr) Then Exit Sub
    ReDim items(1 To UBound(arr, 1), 1 To 1)
    For i = 1 To UBound(arr, 1)
        x = arr(i, 1)
        If Not IsError(x) Then
            If Len(V33TrimName(CStr(x))) > 0 Then n = n + 1: items(n, 1) = CStr(x)
        End If
    Next i
    old = sh.Cells(sh.Rows.Count, 27).End(xlUp).Row
    last = IIf(n = 0, 2, n + 1)
    same = (old = n + 1 And CStr(sh.Range("AA1").Value2) = "사용처 선택 목록(자동)")
    If same Then
        For i = 1 To n
            If StrComp(CStr(sh.Cells(i + 1, 27).Value2), CStr(items(i, 1)), vbBinaryCompare) <> 0 Then same = False: Exit For
        Next i
    End If
    If same Then
        Set referred = ThisWorkbook.Names("V33VendorOptions").RefersToRange
        If referred.Parent.Name = sh.Name And referred.Address = sh.Range("AA2:AA" & last).Address Then Exit Sub
    End If
    If old >= 2 Then sh.Range("AA2:AA" & old).ClearContents
    sh.Range("AA1").Value2 = "사용처 선택 목록(자동)"
    If n > 0 Then
        For i = 1 To n
            sh.Cells(i + 1, 27).NumberFormat = "@"
            sh.Cells(i + 1, 27).Value2 = items(i, 1)
        Next i
    End If
    ThisWorkbook.Names("V33VendorOptions").RefersTo = "='급량'!$AA$2:$AA$" & last
End Sub

Private Sub V33DV(ByVal rg As Range, ByVal kind As Long, ByVal f As String, ByVal message As String, Optional ByVal blank As Boolean = True, Optional ByVal f2 As Variant)
    With rg.Validation
        .Delete
        If IsMissing(f2) Then
            .Add Type:=kind, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=f
        Else
            .Add Type:=kind, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=f, Formula2:=f2
        End If
        .IgnoreBlank = blank
        .ShowInput = False: .ShowError = True
        .ErrorTitle = "입력 오류": .ErrorMessage = message
    End With
End Sub

Private Sub V33BaseAppearance(ByVal rg As Range, ByVal fmt As String, ByVal align As Long, ByVal wrap As Boolean, ByVal bold As Boolean, ByVal fill As Long, ByVal grid As Long)
    Dim k As Variant, borderColor As Long
    With rg
        .Font.Name = "맑은 고딕": .Font.Size = 11: .Font.Bold = bold
        .Font.Italic = False: .Font.Underline = xlUnderlineStyleNone: .Font.Strikethrough = False
        .Font.Color = RGB(33,47,61)
        .VerticalAlignment = xlCenter: .HorizontalAlignment = align: .WrapText = wrap
        .IndentLevel = 0: .Orientation = 0: .ShrinkToFit = False
        .NumberFormat = fmt
        If fill = -1 Then .Interior.Pattern = xlNone Else .Interior.Pattern = xlSolid: .Interior.Color = fill
        .Borders.LineStyle = xlNone
        borderColor = RGB(215,220,227)
        If grid = 1 Then borderColor = RGB(0,0,0)
        For Each k In Array(xlEdgeTop, xlEdgeBottom, xlInsideHorizontal)
            With .Borders(k)
                .LineStyle = xlContinuous: .Weight = xlThin: .Color = borderColor
            End With
        Next k
        If grid = 1 Then
            For Each k In Array(xlEdgeLeft, xlEdgeRight, xlInsideVertical)
                With .Borders(k)
                    .LineStyle = xlContinuous: .Weight = xlThin: .Color = borderColor
                End With
            Next k
        ElseIf grid = 2 Then
            With .Borders(xlEdgeRight)
                .LineStyle = xlContinuous: .Weight = xlThin: .Color = borderColor
            End With
        End If
    End With
End Sub

Private Function V33WonFormat() As String
    V33WonFormat = "_-* #,##0_-;\-* #,##0_-;_-* ""-""_-;_-@_-"
End Function

Public Sub V33MonthPresentation(ByVal sh As Worksheet, ByVal lastRow As Long)
    Dim fc As FormatCondition, a As String, physicalLast As Long
    physicalLast = lastRow
    If sh.Name = "2월" And V33BlankDate(sh.Range("A30").Value2) Then lastRow = 29
    V33BaseAppearance sh.Range("B2:B" & lastRow), "mm""월""\ dd""일""", xlCenter, False, False, RGB(255,255,255), 1
    V33BaseAppearance sh.Range("C2:E" & lastRow), "hh:mm", xlCenter, False, False, -1, 1
    V33BaseAppearance sh.Range("I2:I" & lastRow), "General", xlCenter, True, False, -1, 1
    V33BaseAppearance sh.Range("J2:J" & lastRow), "@", xlCenter, True, False, -1, 0
    V33BaseAppearance sh.Range("K2:K" & lastRow), V33WonFormat(), xlCenter, False, False, -1, 0
    V33DV sh.Range("B2:B" & lastRow), xlValidateList, "평일,휴일", "평일 또는 휴일을 선택하세요.", False
    V33DV sh.Range("C2:C" & lastRow), xlValidateCustom, "=IFERROR(OR(C2="""",AND($A2<>"""",COUNT(C2)=1,C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001,OR(D2="""",D2>C2))),FALSE)", "출근시간은 HH:MM이며 퇴근보다 빨라야 합니다."
    V33DV sh.Range("D2:D" & lastRow), xlValidateCustom, "=IFERROR(OR(D2="""",AND($A2<>"""",COUNT(D2)=1,D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001,OR(C2="""",D2>C2))),FALSE)", "퇴근시간은 HH:MM이며 출근보다 늦어야 합니다."
    V33DV sh.Range("E2:E" & lastRow), xlValidateCustom, "=IFERROR(AND($A2<>"""",COUNT(E2)=1,E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),FALSE)", "제외시간은 HH:MM으로 입력하세요.", False
    V33DV sh.Range("J2:J" & lastRow), xlValidateList, "=V33VendorOptions", "등록된 급량 사용처를 선택하세요."
    V33DV sh.Range("K2:K" & lastRow), xlValidateCustom, "=IFERROR(OR(K2="""",AND($A2<>"""",$J2<>"""",COUNT(K2)=1,K2>=0,K2=INT(K2))),FALSE)", "사용처를 먼저 선택하고 0 이상의 정수 금액을 입력하세요."
    ' Rebuild the three original date/input rules to remove pasted or shifted rules.
    sh.Range("A2:K" & physicalLast).FormatConditions.Delete
    Set fc = sh.Range("A2:A" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($A2<>"""",$B2=""휴일"")")
    fc.Interior.Color = RGB(255,255,0): fc.Font.Color = RGB(255,0,0): fc.StopIfTrue = True
    Set fc = sh.Range("C2:D" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(AND(C2<>"""",OR(COUNT(C2)<>1,C2<0,C2>=1,ABS(C2*1440-ROUND(C2*1440,0))>=0.0000001,AND($C2<>"""",$D2<>"""",$D2<=$C2))),TRUE)")
    fc.Interior.Color = RGB(252,228,225): fc.Font.Color = RGB(153,32,32): fc.StopIfTrue = True
    Set fc = sh.Range("J2:K" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(OR(AND($K2<>"""",OR($J2="""",$A2="""",COUNT($K2)<>1,$K2<0,$K2<>INT($K2))),AND($J2<>"""",SUMPRODUCT(--IFERROR((V33Vendors&"""")=($J2&""""),FALSE))<>1)),TRUE)")
    fc.Interior.Color = RGB(252,228,225): fc.Font.Color = RGB(153,32,32): fc.StopIfTrue = True
    If sh.Name = "2월" Then V33FebruaryReserve sh
    V33MonthBorders sh, lastRow
End Sub

Public Sub V33LedgerPresentation(ByVal sh As Worksheet, ByVal nr As Long)
    If nr < 2 Then Exit Sub
    V33BaseAppearance sh.Range("A2:A" & nr), "@", xlGeneral, True, False, -1, 0
    V33BaseAppearance sh.Range("B2:N" & nr), V33WonFormat(), xlGeneral, False, False, -1, 0
    V33BaseAppearance sh.Range("Q2:Q" & nr), "General", xlCenter, True, False, -1, 0
    sh.Range("A" & nr & ":N" & nr & ",Q" & nr).Borders(xlEdgeBottom).LineStyle = xlNone
    V33DV sh.Range("B2:N" & nr), xlValidateCustom, "=IFERROR(OR(B2="""",AND($A2<>"""",COUNT(B2)=1,B2>=0,B2=INT(B2))),FALSE)", "사용처를 먼저 등록하고 0 이상의 정수 금액을 입력하세요."
End Sub

Public Sub V33SettingsPresentation(ByVal sh As Worksheet)
    V33BaseAppearance sh.Range("B1:B11"), "General", xlCenter, False, True, RGB(255,250,231), 2
    sh.Range("B2:B3,B7:B9").NumberFormat = "0"
    sh.Range("B4:B5").NumberFormat = "hh:mm"
    V33DV sh.Range("B1"), xlValidateWholeNumber, "1901", "1901~9998의 정수 연도를 입력하세요.", False, 9998
    V33DV sh.Range("B2"), xlValidateWholeNumber, "0", "0~24 정수 시간으로 입력하세요.", False, 24
    V33DV sh.Range("B3"), xlValidateWholeNumber, "0", "0~744 정수 시간으로 입력하세요.", False, 744
    V33DV sh.Range("B4"), xlValidateCustom, "=IFERROR(AND(COUNT(B4)=1,B4>=0,B4<B5,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),FALSE)", "종료시간보다 이른 HH:MM 시작시간을 입력하세요.", False
    V33DV sh.Range("B5"), xlValidateCustom, "=IFERROR(AND(COUNT(B5)=1,B5>B4,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),FALSE)", "시작시간보다 늦은 HH:MM 종료시간을 입력하세요.", False
    V33DV sh.Range("B6"), xlValidateList, "예,아니오", "예 또는 아니오를 선택하세요.", False
    V33DV sh.Range("B7"), xlValidateWholeNumber, "0", "0 이상의 정수를 입력하세요.", False, 2147483647
    V33DV sh.Range("B8"), xlValidateWholeNumber, "0", "0~2208 정수 시간으로 입력하세요.", False, 2208
    V33DV sh.Range("B9"), xlValidateWholeNumber, "0", "0 이상의 정수를 입력하세요.", False, 2147483647
    V33DV sh.Range("B10:B11"), xlValidateList, "예,아니오", "예 또는 아니오를 선택하세요.", False
End Sub

' Snapshot constant text as explicitly quoted Excel literals, not parseable formulas.
Public Function V33TypedSnapshot(ByVal rg As Range) As Variant
    Dim data As Variant, values As Variant, r As Long, c As Long
    data = rg.Formula2: values = rg.Value2
    For r = 1 To UBound(data, 1)
        For c = 1 To UBound(data, 2)
            If VarType(values(r, c)) = vbString Then
                If Not rg.Cells(r, c).HasFormula Then data(r, c) = "'" & CStr(values(r, c))
            End If
        Next c
    Next r
    V33TypedSnapshot = data
End Function

Private Function V33BlankDate(ByVal x As Variant) As Boolean
    If IsError(x) Then Exit Function
    V33BlankDate = (Len(CStr(x)) = 0)
End Function

Public Sub V33FebruaryReserve(ByVal sh As Worksheet)
    If V33BlankDate(sh.Range("A30").Value2) Then
        sh.Range("A30:K30").Borders.LineStyle = xlNone
        sh.Range("A30:K30").Interior.Pattern = xlNone
        sh.Range("B30:E30,J30:K30").Validation.Delete
        sh.Range("E30:H30").NumberFormat = ";;;"
        With sh.Range("A29:I29").Borders(xlEdgeBottom)
            .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0,0,0)
        End With
    Else
        sh.Range("E30").NumberFormat = "hh:mm"
        sh.Range("F30").NumberFormat = sh.Range("F29").NumberFormat
        sh.Range("G30:H30").NumberFormat = "0"
        sh.Range("B30").Interior.Color = RGB(255,255,255)
        sh.Range("F30:H30").Interior.Color = RGB(255,255,255)
    End If
End Sub

' Keep the remarks grid and the two vertical separators without horizontal tail borders.
Public Sub V33MonthBorders(ByVal sh As Worksheet, ByVal lastRow As Long)
    Dim edge As Variant
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal)
        With sh.Range("I1:I" & lastRow).Borders(edge)
            .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0,0,0)
        End With
    Next edge
    V33MonthRails sh
End Sub

Public Sub V33MonthRails(ByVal sh As Worksheet)
    Dim cfg As Worksheet, activeLast As Long
    activeLast = 2
    Set cfg = ThisWorkbook.Worksheets("설정")
    If Val(sh.Name) Mod 3 = 0 Then
        If Not IsError(cfg.Range("B10").Value2) Then If cfg.Range("B10").Value2 = "예" Then activeLast = activeLast + 7
        If Not IsError(cfg.Range("B11").Value2) Then If cfg.Range("B11").Value2 = "예" Then activeLast = activeLast + 7
    End If
    With sh.Range("J1:J50").Borders(xlEdgeLeft)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0,0,0)
    End With
    ' The existing summary outline shares the K/L boundary. Keep it medium.
    With sh.Range("K1:K" & activeLast).Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .Weight = xlMedium: .Color = RGB(0,0,0)
    End With
    With sh.Range("K" & (activeLast + 1) & ":K50").Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0,0,0)
    End With
End Sub
