Option Explicit

Private Function CompactLastRow(ByVal m As Long) As Long
    Select Case m
        Case 2: CompactLastRow = 30
        Case 4, 6, 9, 11: CompactLastRow = 31
        Case Else: CompactLastRow = 32
    End Select
End Function

Private Function CompactRef(ByVal m As Long, ByVal addr As String) As String
    CompactRef = "'" & m & "월'!" & addr
End Function

Private Function CompactGuard(ByVal guard As String, ByVal expr As String) As String
    CompactGuard = "IF(" & guard & ",""설정 오류""," & expr & ")"
End Function

Private Function CompactQuote(ByVal expr As String) As String
    CompactQuote = """" & Replace(expr, """", """""") & """"
End Function

Private Function CompactItem(ByVal r As Long, ByVal hourOn As Boolean, ByVal mealOn As Boolean, ByVal hours As Variant, ByVal meals As Variant, ByVal monthly As Variant, ByVal labels As Boolean) As String
    Dim i As Long, s As String
    i = r - 1
    If hourOn Then
        If i < 8 Then
            s = hours(i): GoTo Found
        End If
        i = i - 8
    End If
    If mealOn Then
        If i < 8 Then
            s = meals(i): GoTo Found
        End If
        i = i - 8
    End If
    If i < 2 Then
        s = monthly(i): GoTo Found
    End If
    CompactItem = """"""
    Exit Function
Found:
    If labels Then s = CompactQuote(s)
    CompactItem = s
End Function

Public Sub V33CompactRestore(ByVal sh As Worksheet, ByVal m As Long, ByVal lastRow As Long)
    Dim guardH As String, guardM As String, switchH As String, switchM As String
    Dim hlimit As String, haccepted As String, htotal As String, mtotal As String
    Dim p1 As String, p2 As String, q1 As String, q2 As String, q3 As String
    Dim hRaw As String, mRaw As String, hLabels As Variant, mLabels As Variant, monthLabels As Variant
    Dim hValues As Variant, mValues As Variant, monthValues As Variant
    Dim m1 As Long, m2 As Long, sumRow As Long, mm As Long, i As Long, r As Long, col As Long
    Dim hours As Variant, meals As Variant, monthly As Variant, labels As Boolean, f As String
    guardH = "OR(설정!$B$12<>""정상"",설정!$B$14<>""정상"")"
    guardM = "OR(설정!$B$12<>""정상"",설정!$B$13<>""정상"")"
    switchH = "설정!$B$11=""예""": switchM = "설정!$B$10=""예"""
    m1 = m - 2: m2 = m - 1: sumRow = lastRow + 1
    p1 = CompactRef(m1, "$M$2"): p2 = CompactRef(m2, "$M$2")
    q1 = CompactRef(m1, "$H$" & (CompactLastRow(m1) + 1))
    q2 = CompactRef(m2, "$H$" & (CompactLastRow(m2) + 1)): q3 = "$H$" & sumRow
    ' V33RestoreMonth restores the original canonical monthly limit in M17 first.
    hlimit = Mid$(CStr(sh.Range("M17").Formula2), 2)
    haccepted = CompactGuard(guardH, "MIN(MAX(0,$F$" & sumRow & ")," & hlimit & ")")
    htotal = "SUM(" & p1 & "," & p2 & "," & haccepted & ")"
    mtotal = "SUM(" & q1 & "," & q2 & "," & q3 & ")"
    For mm = m1 To m
        If mm > m1 Then hRaw = hRaw & ",": mRaw = mRaw & ","
        hRaw = hRaw & "MIN(MAX(0," & CompactRef(mm, "$F$" & (CompactLastRow(mm) + 1)) & "),MAX(0,VALUE(설정!$B$3))/24)"
        mRaw = mRaw & "MIN(SUM(" & CompactRef(mm, "$G$2:$H$" & CompactLastRow(mm)) & "),MAX(0,VALUE(설정!$B$7)))"
    Next mm
    hLabels = Array("분기상한", m1 & "월", m2 & "월", m & "월", "분기초근합계", "분기미달", "분기초과", "초근분기상한적용")
    mLabels = Array("분기급량상한", m1 & "월", m2 & "월", m & "월", "분기급량합계", "분기급량미달", "분기급량초과", "급량분기상한적용")
    monthLabels = Array("월상한시간", "월인정시간")
    hValues = Array("MAX(0,VALUE(설정!$B$8))", p1, p2, haccepted, htotal, "MAX(0,설정!$B$8/24-" & htotal & ")", "MAX(0,SUM(" & hRaw & ")-설정!$B$8/24)", "설정!$B$11")
    mValues = Array("MAX(0,VALUE(설정!$B$9))", q1, q2, q3, mtotal, "MAX(0,설정!$B$9-" & mtotal & ")", "MAX(0,SUM(" & mRaw & ")-설정!$B$9)", "설정!$B$10")
    monthValues = Array(hlimit, haccepted)
    For i = 0 To 7
        hValues(i) = CompactGuard(guardH, CStr(hValues(i)))
        mValues(i) = CompactGuard(guardM, CStr(mValues(i)))
    Next i
    For col = 12 To 13
        labels = (col = 12)
        If labels Then
            hours = hLabels: meals = mLabels: monthly = monthLabels
        Else
            hours = hValues: meals = mValues: monthly = monthValues
        End If
        For r = 1 To 18
            f = "=IF(" & switchH & ",IF(" & switchM & "," & CompactItem(r, True, True, hours, meals, monthly, labels) & "," & CompactItem(r, True, False, hours, meals, monthly, labels) & "),IF(" & switchM & "," & CompactItem(r, False, True, hours, meals, monthly, labels) & "," & CompactItem(r, False, False, hours, meals, monthly, labels) & "))"
            sh.Cells(r, col).Formula2 = f
        Next r
    Next col
    For r = sumRow + 1 To sumRow + 2
        f = CStr(sh.Cells(r, 6).Formula2)
        sh.Cells(r, 6).Formula2 = Replace(f, "$M$17", "INDEX($M$1:$M$18,1+8*(설정!$B$10=""예"")+8*(설정!$B$11=""예""))")
    Next r
    V33StyleCompactSheet sh
End Sub

Public Sub V33FormatCompactSummaries()
    Dim m As Long
    For m = 3 To 12 Step 3
        V33StyleCompactSheet ThisWorkbook.Worksheets(CStr(m) & "월")
    Next m
End Sub

Private Sub V33StyleCompactSheet(ByVal sh As Worksheet)
    Dim cfg As Worksheet, hourOn As Boolean, mealOn As Boolean, h As Long, q As Long, monthRow As Long
    Dim active As Range, edge As Variant
    Set cfg = ThisWorkbook.Worksheets("설정")
    If Not IsError(cfg.Range("B11").Value2) Then hourOn = (cfg.Range("B11").Value2 = "예")
    If Not IsError(cfg.Range("B10").Value2) Then mealOn = (cfg.Range("B10").Value2 = "예")
    If hourOn Then h = 8
    If mealOn Then q = 8
    monthRow = 1 + h + q
    With sh.Range("L1:M18")
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
        .Font.Name = "맑은 고딕"
        .Font.Size = 11
        .Font.Color = RGB(33, 47, 61)
        .Font.Bold = False
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    sh.Range("L1:L18").NumberFormat = "h:mm;@"
    sh.Range("M1:M18").NumberFormat = "0"
    Set active = sh.Range("L1:M" & (monthRow + 1))
    active.Interior.Color = RGB(237, 241, 246)
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal)
        With active.Borders(edge)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(215, 220, 227)
        End With
    Next edge
    If hourOn Then
        sh.Range("M2:M7").NumberFormat = "[h]:mm"
        sh.Range("L5:M5").Interior.Color = RGB(216, 233, 245)
        sh.Range("L5:M5").Font.Bold = True
    End If
    If mealOn Then
        sh.Range("L" & (h + 5) & ":M" & (h + 5)).Interior.Color = RGB(216, 233, 245)
        sh.Range("L" & (h + 5) & ":M" & (h + 5)).Font.Bold = True
    End If
    sh.Range("M" & monthRow & ":M" & (monthRow + 1)).NumberFormat = "[h]:mm"
    sh.Range("L" & (monthRow + 1) & ":M" & (monthRow + 1)).Interior.Color = RGB(216, 233, 245)
    sh.Range("L" & (monthRow + 1) & ":M" & (monthRow + 1)).Font.Bold = True
    If hourOn Then V33CompactOutline sh.Range("L1:M8")
    If mealOn Then V33CompactOutline sh.Range("L" & (h + 1) & ":M" & (h + 8))
    V33CompactOutline sh.Range("L" & monthRow & ":M" & (monthRow + 1))
End Sub

Private Sub V33CompactOutline(ByVal block As Range)
    Dim edge As Variant
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
        With block.Borders(edge)
            .LineStyle = xlContinuous
            .Weight = xlThick
            .Color = RGB(0, 0, 0)
        End With
    Next edge
End Sub

Public Sub V33RefreshFebruaryGrid()
    Dim sh As Worksheet, last As Long, edge As Variant
    Set sh = ThisWorkbook.Worksheets("2월")
    last = Day(DateSerial(V33GeneratedYearValue(), 3, 0)) + 1
    sh.Range("A30:H30").Borders.LineStyle = xlNone
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal, xlInsideVertical)
        With sh.Range("A1:H" & last).Borders(edge)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
    Next edge
End Sub
