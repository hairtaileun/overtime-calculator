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
        If sh.name = CStr(m) & "월" Then V33FixedMonth = m: Exit Function
    Next m
End Function

Public Function V33DatesCanonical(ByVal sh As Worksheet, ByVal m As Long) As Boolean
    Dim r As Long, dt As Date, v As Variant, y As Long
    y = V33GeneratedYearValue()
    For r = 2 To V33FixedLast(m)
        dt = DateSerial(y, m, r - 1)
        v = sh.Cells(r, 1).Value2
        If IsError(v) Then Exit Function
        If month(dt) <> m Then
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
                    V33SaveGuardMessage = V33SaveGuardMessage & " " & sh.name & "!" & c.Address(False, False)
                    V33HasBrokenRefs = True
                    Exit Function
                End If
            Next i
        End If
    Next c
End Function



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
        Set referred = ThisWorkbook.names("V33VendorOptions").RefersToRange
        If referred.Parent.name = sh.name And referred.Address = sh.Range("AA2:AA" & last).Address Then Exit Sub
    End If
    If old >= 2 Then sh.Range("AA2:AA" & old).ClearContents
    sh.Range("AA1").Value2 = "사용처 선택 목록(자동)"
    If n > 0 Then
        For i = 1 To n
            sh.Cells(i + 1, 27).Formula2 = "'" & items(i, 1)
        Next i
    End If
    ThisWorkbook.names("V33VendorOptions").RefersTo = "='급량'!$AA$2:$AA$" & last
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
        .Font.name = "맑은 고딕": .Font.Size = 11: .Font.bold = bold
        .Font.Italic = False: .Font.Underline = xlUnderlineStyleNone: .Font.Strikethrough = False
        .Font.Color = RGB(33, 47, 61)
        .VerticalAlignment = xlCenter: .HorizontalAlignment = align: .WrapText = wrap
        .IndentLevel = 0: .Orientation = 0: .ShrinkToFit = False
        .NumberFormat = fmt
        If fill = -1 Then .Interior.Pattern = xlNone Else .Interior.Pattern = xlSolid: .Interior.Color = fill
        .Borders.LineStyle = xlNone
        borderColor = RGB(215, 220, 227)
        If grid = 1 Then borderColor = RGB(0, 0, 0)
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
    If sh.name = "2월" And V33BlankDate(sh.Range("A30").Value2) Then lastRow = 29
    V33BaseAppearance sh.Range("B2:B" & lastRow), "mm""월""\ dd""일""", xlCenter, False, False, RGB(255, 255, 255), 1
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
    fc.Interior.Color = RGB(255, 255, 0): fc.Font.Color = RGB(255, 0, 0): fc.StopIfTrue = True
    Set fc = sh.Range("C2:D" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(AND(C2<>"""",OR(COUNT(C2)<>1,C2<0,C2>=1,ABS(C2*1440-ROUND(C2*1440,0))>=0.0000001,AND($C2<>"""",$D2<>"""",$D2<=$C2))),TRUE)")
    fc.Interior.Color = RGB(252, 228, 225): fc.Font.Color = RGB(153, 32, 32): fc.StopIfTrue = True
    Set fc = sh.Range("J2:K" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(OR(AND($K2<>"""",OR($J2="""",$A2="""",COUNT($K2)<>1,$K2<0,$K2<>INT($K2))),AND($J2<>"""",SUMPRODUCT(--IFERROR((V33Vendors&"""")=($J2&""""),FALSE))<>1)),TRUE)")
    fc.Interior.Color = RGB(252, 228, 225): fc.Font.Color = RGB(153, 32, 32): fc.StopIfTrue = True
    If sh.name = "2월" Then V33FebruaryReserve sh
    V33MonthBorders sh, lastRow
End Sub

Public Sub V33LedgerPresentation(ByVal sh As Worksheet, ByVal nr As Long)
    Dim fc As FormatCondition
    If nr < 2 Then Exit Sub
    V33BaseAppearance sh.Range("A2:A" & nr), "@", xlGeneral, True, False, -1, 0
    V33BaseAppearance sh.Range("B2:N" & nr), V33WonFormat(), xlGeneral, False, False, -1, 0
    V33BaseAppearance sh.Range("Q2:Q" & nr), "General", xlCenter, True, False, -1, 0
    sh.Range("A" & nr & ":N" & nr & ",Q" & nr).Borders(xlEdgeBottom).LineStyle = xlNone
    V33DV sh.Range("B2:N" & nr), xlValidateCustom, "=IFERROR(OR(B2="""",AND($A2<>"""",COUNT(B2)=1,B2>=0,B2=INT(B2))),FALSE)", "사용처를 먼저 등록하고 0 이상의 정수 금액을 입력하세요."
    sh.Range("A2:Q" & nr).FormatConditions.Delete
    Set fc = sh.Range("A2:Q" & nr).FormatConditions.Add(Type:=xlExpression, Formula1:="=OR(AND(ISTEXT($O2),$O2<>""""),AND(ISTEXT($P2),$P2<>""""))")
    fc.Interior.Color = RGB(252, 228, 225): fc.Font.Color = RGB(153, 32, 32): fc.StopIfTrue = True
End Sub

Public Sub V33SettingsPresentation(ByVal sh As Worksheet)
    V33BaseAppearance sh.Range("B1:B12"), "General", xlCenter, False, True, RGB(255, 250, 231), 2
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
    V33DV sh.Range("B10:B12"), xlValidateList, "예,아니오", "예 또는 아니오를 선택하세요.", False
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
            .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0, 0, 0)
        End With
    Else
        sh.Range("E30").NumberFormat = "hh:mm"
        sh.Range("F30").NumberFormat = sh.Range("F29").NumberFormat
        sh.Range("G30:H30").NumberFormat = "0"
        sh.Range("B30").Interior.Color = RGB(255, 255, 255)
        sh.Range("F30:H30").Interior.Color = RGB(255, 255, 255)
    End If
End Sub

' Keep the remarks grid and the two vertical separators without horizontal tail borders.
Public Sub V33MonthBorders(ByVal sh As Worksheet, ByVal lastRow As Long)
    Dim edge As Variant
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal)
        With sh.Range("I1:I" & lastRow).Borders(edge)
            .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0, 0, 0)
        End With
    Next edge
    V33MonthRails sh
End Sub

Public Sub V33MonthRails(ByVal sh As Worksheet)
    Dim cfg As Worksheet, activeLast As Long
    activeLast = 2
    Set cfg = ThisWorkbook.Worksheets("설정")
    If Val(sh.name) Mod 3 = 0 Then
        If Not IsError(cfg.Range("B10").Value2) Then If cfg.Range("B10").Value2 = "예" Then activeLast = activeLast + 7
        If Not IsError(cfg.Range("B11").Value2) Then If cfg.Range("B11").Value2 = "예" Then activeLast = activeLast + 7
    End If
    With sh.Range("J1:J50").Borders(xlEdgeLeft)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0, 0, 0)
    End With
    ' The existing summary outline shares the K/L boundary. Keep it medium.
    With sh.Range("K1:K" & activeLast).Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .Weight = xlMedium: .Color = RGB(0, 0, 0)
    End With
    With sh.Range("K" & (activeLast + 1) & ":K50").Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(0, 0, 0)
    End With
End Sub


Public Function V33TypedCell(ByVal c As Range) As Variant
    Dim v As Variant
    v = c.Value2
    If VarType(v) = vbString And Not c.HasFormula Then
        V33TypedCell = "'" & CStr(v)
    Else
        V33TypedCell = c.Formula2
    End If
End Function

Private Function V33ValidationMatches(ByVal c As Range, ByVal kind As Long, Optional ByVal listFormula As String = "") As Boolean
    Dim t As Long
    On Error Resume Next
    t = c.Validation.Type
    If Err.Number <> 0 Then
        Err.Clear
        V33ValidationMatches = (kind = -1)
        Exit Function
    End If
    On Error GoTo 0
    If kind < 0 Or t <> kind Then Exit Function
    If Not c.Validation.ShowError Or c.Validation.ShowInput Then Exit Function
    If c.Validation.AlertStyle <> xlValidAlertStop Then Exit Function
    If listFormula <> "" Then If c.Validation.Formula1 <> listFormula Then Exit Function
    V33ValidationMatches = True
End Function

Private Function V33Line(ByVal c As Range, ByVal edge As Long, ByVal weight As Long, ByVal color As Long) As Boolean
    With c.Borders(edge)
        V33Line = (.LineStyle = xlContinuous And .Weight = weight And .Color = color)
    End With
End Function

Public Function V33AppearanceDamaged(ByVal sh As Worksheet, ByVal hit As Range) As Boolean
    Dim rg As Range, c As Range, m As Long, last As Long, fmt As String, kind As Long, list As String
    Dim align As Long, wrap As Boolean, bold As Boolean, fill As Long, expectedCF As Long, activeLast As Long, edgeColor As Long
    Dim cfg As Worksheet, physicalLast As Long
    V33AppearanceDamaged = True
    If sh.name = "설정" Then
        Set rg = Application.Intersect(hit, sh.Range("B1:B12"))
    ElseIf sh.name = "급량" Then
        last = sh.ListObjects("V33Ledger").Range.Rows.Count
        Set rg = Application.Intersect(hit, sh.Range("A2:N" & last & ",Q2:Q" & last))
    Else
        m = V33FixedMonth(sh): physicalLast = V33FixedLast(m): last = physicalLast
        If m = 2 And V33BlankDate(sh.Range("A30").Value2) Then last = 29
        Set rg = Application.Intersect(hit, sh.Range("B2:E" & physicalLast & ",I2:K" & physicalLast))
        activeLast = 2
        If m Mod 3 = 0 Then
            Set cfg = ThisWorkbook.Worksheets("설정")
            If cfg.Range("B10").Value2 = "예" Then activeLast = activeLast + 7
            If cfg.Range("B11").Value2 = "예" Then activeLast = activeLast + 7
        End If
    End If
    If rg Is Nothing Then V33AppearanceDamaged = False: Exit Function
    For Each c In rg.Cells
        fmt = "General": kind = -1: list = "": align = xlCenter: wrap = False: bold = False: fill = -1: expectedCF = 0
        If sh.name = "설정" Then
            bold = True: fill = RGB(255, 250, 231)
            Select Case c.Row
                Case 1: kind = xlValidateWholeNumber
                Case 2, 3, 7, 8, 9: fmt = "0": kind = xlValidateWholeNumber
                Case 4, 5: fmt = "hh:mm": kind = xlValidateCustom
                Case 6, 10, 11, 12: kind = xlValidateList: list = "예,아니오"
            End Select
        ElseIf sh.name = "급량" Then
            align = xlGeneral: expectedCF = 1
            Select Case c.Column
                Case 1: fmt = "@": wrap = True
                Case 17: align = xlCenter: wrap = True
                Case Else: fmt = V33WonFormat(): kind = xlValidateCustom
            End Select
        Else
            Select Case c.Column
                Case 2: fmt = "mm""월""\ dd""일""": kind = xlValidateList: list = "평일,휴일": fill = RGB(255, 255, 255)
                Case 3, 4: fmt = "hh:mm": kind = xlValidateCustom: expectedCF = 1
                Case 5: fmt = "hh:mm": kind = xlValidateCustom
                Case 9: wrap = True
                Case 10: fmt = "@": wrap = True: kind = xlValidateList: list = "=V33VendorOptions": expectedCF = 1
                Case 11: fmt = V33WonFormat(): kind = xlValidateCustom: expectedCF = 1
            End Select
            If c.Row > last Then
                fill = -1: kind = -1: list = "": expectedCF = 0
                If c.Column = 5 Then fmt = ";;;"
            End If
        End If
        If fmt = V33WonFormat() Then
            If Not V33AccountingFormatMatches(CStr(c.NumberFormat)) Then Exit Function
        Else
            If Not (Replace(c.NumberFormat, "\", "") = Replace(fmt, "\", "") Or (fmt = "General" And c.NumberFormat = "G/표준")) Then Exit Function
        End If
        If c.HorizontalAlignment <> align Or c.VerticalAlignment <> xlCenter Or c.WrapText <> wrap Then Exit Function
        With c.Font
            If .name <> "맑은 고딕" Or .Size <> 11 Or .bold <> bold Or .Italic Or .Strikethrough Or .Underline <> xlUnderlineStyleNone Or .Color <> RGB(33, 47, 61) Then Exit Function
        End With
        If c.IndentLevel <> 0 Or (c.Orientation <> 0 And c.Orientation <> xlHorizontal) Or c.ShrinkToFit Then Exit Function
        If fill = -1 Then
            If c.Interior.Pattern <> xlNone Then Exit Function
        Else
            If c.Interior.Pattern <> xlSolid Or c.Interior.Color <> fill Then Exit Function
        End If
        If Not V33ValidationMatches(c, kind, list) Then Exit Function
        If Not V33ExactValidation(c, kind) Then Exit Function
        If c.FormatConditions.Count <> expectedCF Then Exit Function
        If expectedCF = 1 Then
            If c.FormatConditions(1).Type <> xlExpression Then Exit Function
            If m > 0 Then
                If c.Column <= 4 Then
                    If c.FormatConditions(1).AppliesTo.Address <> sh.Range("C2:D" & last).Address Then Exit Function
                Else
                    If c.FormatConditions(1).AppliesTo.Address <> sh.Range("J2:K" & last).Address Then Exit Function
                End If
            ElseIf sh.name = "급량" Then
                If c.FormatConditions(1).AppliesTo.Address <> sh.Range("A2:Q" & last).Address Then Exit Function
            End If
        End If
        If m > 0 Then
            If c.Row <= last Then
                edgeColor = RGB(0, 0, 0)
                If c.Column >= 10 Then edgeColor = RGB(215, 220, 227)
                If Not V33Line(c, xlEdgeTop, xlThin, edgeColor) Then Exit Function
                If c.Column <= 9 Then If Not V33Line(c, xlEdgeLeft, xlThin, RGB(0, 0, 0)) Then Exit Function
            End If
            If c.Column = 10 Then If Not V33Line(c, xlEdgeLeft, xlThin, RGB(0, 0, 0)) Then Exit Function
            If c.Column = 11 Then
                If Not V33Line(c, xlEdgeRight, IIf(c.Row <= activeLast, xlMedium, xlThin), RGB(0, 0, 0)) Then Exit Function
            End If
        ElseIf sh.name = "설정" Then
            If Not V33Line(c, xlEdgeRight, xlThin, RGB(215, 220, 227)) Then Exit Function
        Else
            If Not V33Line(c, xlEdgeTop, xlThin, RGB(215, 220, 227)) Then Exit Function
        End If
        If c.Borders(xlDiagonalDown).LineStyle <> xlNone Or c.Borders(xlDiagonalUp).LineStyle <> xlNone Then Exit Function
    Next c
    V33AppearanceDamaged = False
End Function

Private Function V33ExactValidation(ByVal c As Range, ByVal kind As Long) As Boolean
    Dim f As String, f2 As String, blank As Boolean, a As String, r As String
    If kind < 0 Then V33ExactValidation = True: Exit Function
    r = CStr(c.Row): a = c.Address(False, False)
    If c.Worksheet.name = "설정" Then
        Select Case c.Row
            Case 1: f = "1901": blank = False: f2 = "9998"
            Case 2: f = "0": blank = False: f2 = "24"
            Case 3: f = "0": blank = False: f2 = "744"
            Case 4: f = "=IFERROR(AND(COUNT(B4)=1,B4>=0,B4<B5,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),FALSE)": blank = False
            Case 5: f = "=IFERROR(AND(COUNT(B5)=1,B5>B4,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),FALSE)": blank = False
            Case 6: f = "예,아니오": blank = False
            Case 7: f = "0": blank = False: f2 = "2147483647"
            Case 8: f = "0": blank = False: f2 = "2208"
            Case 9: f = "0": blank = False: f2 = "2147483647"
            Case 10: f = "예,아니오": blank = False
            Case 11: f = "예,아니오": blank = False
        End Select
    ElseIf c.Worksheet.name = "급량" Then
        f = Replace(Replace("=IFERROR(OR(@CELL@="""",AND($A@ROW@<>"""",COUNT(@CELL@)=1,@CELL@>=0,@CELL@=INT(@CELL@))),FALSE)", "@ROW@", r), "@CELL@", a): blank = True
    Else
        Select Case c.Column
            Case 2: f = "평일,휴일": blank = False
            Case 3: f = Replace("=IFERROR(OR(C@ROW@="""",AND($A@ROW@<>"""",COUNT(C@ROW@)=1,C@ROW@>=0,C@ROW@<1,ABS(C@ROW@*1440-ROUND(C@ROW@*1440,0))<0.0000001,OR(D@ROW@="""",D@ROW@>C@ROW@))),FALSE)", "@ROW@", r): blank = True
            Case 4: f = Replace("=IFERROR(OR(D@ROW@="""",AND($A@ROW@<>"""",COUNT(D@ROW@)=1,D@ROW@>=0,D@ROW@<1,ABS(D@ROW@*1440-ROUND(D@ROW@*1440,0))<0.0000001,OR(C@ROW@="""",D@ROW@>C@ROW@))),FALSE)", "@ROW@", r): blank = True
            Case 5: f = Replace("=IFERROR(AND($A@ROW@<>"""",COUNT(E@ROW@)=1,E@ROW@>=0,E@ROW@<1,ABS(E@ROW@*1440-ROUND(E@ROW@*1440,0))<0.0000001),FALSE)", "@ROW@", r): blank = False
            Case 10: f = "=V33VendorOptions": blank = True
            Case 11: f = Replace("=IFERROR(OR(K@ROW@="""",AND($A@ROW@<>"""",$J@ROW@<>"""",COUNT(K@ROW@)=1,K@ROW@>=0,K@ROW@=INT(K@ROW@))),FALSE)", "@ROW@", r): blank = True
        End Select
    End If
    With c.Validation
        If .Formula1 <> f Or .IgnoreBlank <> blank Then Exit Function
        If f2 <> "" Then If .Formula2 <> f2 Then Exit Function
    End With
    V33ExactValidation = True
End Function


Private Function V33AccountingFormatMatches(ByVal fmt As String) As Boolean
    Dim parts As Variant
    fmt = Replace(Replace(Replace(fmt, "\", ""), " ", ""), ChrW(160), "")
    parts = Split(fmt, ";")
    If UBound(parts) <> 3 Then Exit Function
    If InStr(parts(0), "#,##0") = 0 Or InStr(parts(1), "#,##0") = 0 Then Exit Function
    If InStr(parts(0), ".") Or InStr(parts(1), ".") Then Exit Function
    If InStr(parts(2), """-""") = 0 Then Exit Function
    If InStr(parts(3), "@") = 0 Then Exit Function
    V33AccountingFormatMatches = True
End Function
