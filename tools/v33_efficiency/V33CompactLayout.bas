Option Explicit















Public Sub V33FormatCompactSummaries()
    Dim m As Long
    For m = 3 To 12 Step 3
        V33StyleCompactSheet ThisWorkbook.Worksheets(CStr(m) & "월")
    Next m
End Sub

Private Sub V33StyleResult(ByVal cell As Range, ByVal kind As String)
    Dim st As Style, nm As String, fmt As String
    fmt = cell.NumberFormat
    For Each st In ThisWorkbook.Styles
        If (kind = "Good" And (st.name = "Good" Or st.NameLocal = "좋음")) Or (kind = "Neutral" And (st.name = "Neutral" Or st.NameLocal = "보통")) Then
            nm = st.name: Exit For
        End If
    Next st
    If nm = "" Then Err.Raise 5, , "Missing built-in style: " & kind
    cell.Style = nm
    cell.NumberFormat = fmt
    cell.Font.name = "맑은 고딕": cell.Font.Size = 11
    cell.Font.bold = (kind = "Good")
    cell.HorizontalAlignment = xlCenter: cell.VerticalAlignment = xlCenter
End Sub

Private Sub V33StyleCompactSheet(ByVal sh As Worksheet)
    Dim cfg As Worksheet, hourOn As Boolean, mealOn As Boolean, h As Long, q As Long, monthRow As Long
    Dim active As Range, edge As Variant, last As Long
    Set cfg = ThisWorkbook.Worksheets("설정")
    If Val(sh.name) Mod 3 = 0 Then
        If Not IsError(cfg.Range("B11").Value2) Then hourOn = (cfg.Range("B11").Value2 = "예")
        If Not IsError(cfg.Range("B10").Value2) Then mealOn = (cfg.Range("B10").Value2 = "예")
        last = 16
    Else
        last = 2
    End If
    If hourOn Then h = 7
    If mealOn Then q = 7
    monthRow = 1 + h + q
    With sh.Range("L1:M" & last)
        .Style = "Normal"
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
        .Font.name = "맑은 고딕"
        .Font.Size = 11
        .Font.Color = RGB(33, 47, 61)
        .Font.bold = False
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    sh.Range("L1:L" & last).NumberFormat = "h:mm;@"
    sh.Range("M1:M" & last).NumberFormat = "0"
    Set active = sh.Range("L1:M" & (monthRow + 1))
    active.Interior.Color = RGB(237, 241, 246)
    If hourOn Then
        sh.Range("M2:M7").NumberFormat = "[h]:mm"
        sh.Range("L5").Font.bold = True
        V33StyleResult sh.Range("M5"), "Good"
        V33StyleResult sh.Range("M6"), "Neutral"
        V33StyleResult sh.Range("M7"), "Neutral"
    End If
    If mealOn Then
        sh.Range("L" & (h + 5)).Font.bold = True
        V33StyleResult sh.Range("M" & (h + 5)), "Good"
        V33StyleResult sh.Range("M" & (h + 6)), "Neutral"
        V33StyleResult sh.Range("M" & (h + 7)), "Neutral"
    End If
    sh.Range("M" & monthRow & ":M" & (monthRow + 1)).NumberFormat = "[h]:mm"
    sh.Range("L" & (monthRow + 1)).Font.bold = True
    V33StyleResult sh.Range("M" & (monthRow + 1)), "Good"
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal)
        With active.Borders(edge)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(215, 220, 227)
        End With
    Next edge
    If hourOn Then V33CompactOutline sh.Range("L1:M7")
    If mealOn Then V33CompactOutline sh.Range("L" & (h + 1) & ":M" & (h + 7))
    V33CompactOutline sh.Range("L" & monthRow & ":M" & (monthRow + 1))
    V33MonthRails sh
End Sub

Private Sub V33CompactOutline(ByVal block As Range)
    Dim edge As Variant
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight)
        With block.Borders(edge)
            .LineStyle = xlContinuous
            .Weight = xlMedium
            .Color = RGB(0, 0, 0)
        End With
    Next edge
End Sub

Public Sub V33RefreshFebruaryGrid()
    Dim sh As Worksheet, last As Long, edge As Variant
    Set sh = ThisWorkbook.Worksheets("2월")
    last = Day(DateSerial(V33GeneratedYearValue(), 3, 0)) + 1
    V33MonthPresentation sh, 30
    sh.Range("A30:I30").Borders.LineStyle = xlNone
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal, xlInsideVertical)
        With sh.Range("A1:I" & last).Borders(edge)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
    Next edge
    V33MonthBorders sh, last
End Sub
