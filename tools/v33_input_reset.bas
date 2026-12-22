Public Function V33GeneratedYearValue() As Long
    V33GeneratedYearValue = CLng(Evaluate(ThisWorkbook.Names("V33GeneratedYear").RefersTo))
End Function

Public Function V33LedgerLast(ByVal sh As Worksheet) As Long
    Dim q As Range, c As Range
    V33LedgerLast = sh.ListObjects("V33Ledger").Range.Rows.Count
    For Each q In sh.Range("A:N,Q:Q").Areas
        Set c = q.Find(What:="*", After:=q.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
        If Not c Is Nothing Then If c.Row > V33LedgerLast Then V33LedgerLast = c.Row
    Next q
End Function

Public Sub V33SetLedgerFormula(ByVal sh As Worksheet, ByVal r As Long)
    Dim m As Long, lastRow As Long, a As String, ref As String, pieces As String, j As String, k As String, dt As String, guard As String
    a = "A" & r
    For m = 1 To 12
        Select Case m
            Case 2: lastRow = 30
            Case 4, 6, 9, 11: lastRow = 31
            Case Else: lastRow = 32
        End Select
        ref = "'" & m & "월'!$"
        j = ref & "J$2:$J$" & lastRow: k = ref & "K$2:$K$" & lastRow: dt = ref & "A$2:$A$" & lastRow
        If m > 1 Then pieces = pieces & ","
        guard = "(" & dt & ">0)*(" & dt & "*1=" & dt & ")*(INT(" & dt & ")=" & dt & ")*(YEAR(" & dt & ")=V33GeneratedYear)*(MONTH(" & dt & ")=" & m & ")*(" & k & "<>"""")*(" & k & "*1=" & k & ")*(" & k & ">=0)"
        pieces = pieces & "SUMPRODUCT(--IFERROR((" & j & "&"""")=(" & a & "&""""),FALSE),IFERROR(" & guard & ",0),IFERROR(" & k & "*1,0))"
    Next m
    sh.Cells(r, 15).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(OR(LEN(TRIM(SUBSTITUTE(" & a & ",CHAR(160),"" "")))=0,LEN(" & a & ")>255),""사용처 오류"",IF(SUMPRODUCT(--IFERROR((V33Vendors&"""")=(" & a & "&""""),FALSE))<>1,""중복"",SUM(" & pieces & ")))),""사용처 오류"")"
    sh.Cells(r, 16).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(COUNT(O" & r & ")<>1,O" & r & ",IF(OR(COUNTA(B" & r & ":N" & r & ")<>COUNT(B" & r & ":N" & r & "),MIN(B" & r & ":N" & r & ")<0),""금액 오류"",SUM(B" & r & ":N" & r & ")-O" & r & "))),""금액 오류"")"
End Sub

Public Sub RegenerateAllMonthB()
    V33RequestReset V33GeneratedYearValue()
End Sub

Public Sub V33RequestReset(ByVal requestedYear As Long)
    Dim msg As String
    msg = CStr(requestedYear) & "년으로 재생성합니다." & vbCrLf & _
          "모든 월의 출퇴근·제외시간·비고·급량 사용내역과 급량 장부의 이월금·신청금액·비고가 초기화됩니다." & vbCrLf & _
          "기존 파일을 별도로 보관하세요. 계속하시겠습니까?"
    If requestedYear <> 2027 Then msg = msg & vbCrLf & "2027년 외에는 주말만 지정됩니다. 공휴일은 직접 지정하세요."
    V33ApplyReset requestedYear, (MsgBox(msg, vbYesNo + vbExclamation + vbDefaultButton2, "기준년도 재생성") = vbYes)
End Sub

Public Sub V33ApplyReset(ByVal requestedYear As Long, ByVal approved As Boolean, Optional ByVal failAfterMonth As Long = 0)
    Dim cfg As Worksheet, led As Worksheet, sh As Worksheet, m As Long, r As Long, lastRow As Long, dt As Date, key As String
    Dim prior As Boolean, n As Long, errMsg As String, holidays As String, oldYear As Long, oldB1 As Variant, oldB15 As Variant
    Dim snapshots(1 To 12) As Variant, ledgerSnapshot As Variant, ledgerLast As Long, tableRows As Long, endRows(1 To 12) As Long
    Dim prepared As Boolean, oldCalc As XlCalculation
    If Not approved Then Exit Sub
    If requestedYear < 1901 Or requestedYear > 9998 Then Err.Raise 5, , "Invalid year"
    prior = Application.EnableEvents: oldCalc = Application.Calculation
    On Error GoTo Failed
    Set cfg = ThisWorkbook.Worksheets("설정"): Set led = ThisWorkbook.Worksheets("급량")
    If cfg.ProtectContents Or led.ProtectContents Then Err.Raise 5, , "재생성 대상 시트가 보호되어 있습니다."
    oldYear = V33GeneratedYearValue(): oldB1 = cfg.Range("B1").Formula: oldB15 = cfg.Range("B15").Formula
    For m = 1 To 12
        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
        If sh.ProtectContents Then Err.Raise 5, , "재생성 대상 시트가 보호되어 있습니다."
        Select Case m
            Case 2: lastRow = 30
            Case 4, 6, 9, 11: lastRow = 31
            Case Else: lastRow = 32
        End Select
        endRows(m) = lastRow
        snapshots(m) = sh.Range("A1:M" & (lastRow + 4)).Formula2
    Next m
    ledgerLast = V33LedgerLast(led): tableRows = led.ListObjects("V33Ledger").Range.Rows.Count
    ledgerSnapshot = led.Range("A2:Q" & ledgerLast).Formula2
    prepared = True
    Application.EnableEvents = False: Application.Calculation = xlCalculationManual
    ThisWorkbook.Names("V33GeneratedYear").RefersTo = "=" & requestedYear
    cfg.Range("B1").Value2 = requestedYear: cfg.Range("B15").Formula = "=V33GeneratedYear"
    holidays = "|0101|0208|0209|0301|0503|0505|0513|0719|0816|0914|0915|0916|1004|1011|1227|"
    For m = 1 To 12
        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월"): lastRow = endRows(m)
        sh.Range("C2:D" & lastRow & ",I2:K" & lastRow).ClearContents
        V33RestoreMonth sh, m, lastRow
        For r = 2 To lastRow
            dt = DateSerial(requestedYear, m, r - 1): key = Format(dt, "mmdd")
            If Month(dt) <> m Then
                sh.Cells(r, 1).ClearContents: sh.Cells(r, 2).ClearContents
            Else
                sh.Cells(r, 1).Value2 = CDbl(dt)
                If Weekday(dt, vbMonday) >= 6 Or (requestedYear = 2027 And InStr(1, holidays, "|" & key & "|") > 0) Then
                    sh.Cells(r, 2).Value2 = "휴일"
                Else
                    sh.Cells(r, 2).Value2 = "평일"
                End If
            End If
        Next r
        If failAfterMonth = m Then Err.Raise 5, , "Injected reset failure"
    Next m
    If ledgerLast > tableRows Then led.ListObjects("V33Ledger").Resize led.Range("A1:Q" & ledgerLast)
    led.Range("B2:N" & ledgerLast & ",Q2:Q" & ledgerLast).ClearContents
    For r = 2 To ledgerLast: V33SetLedgerFormula led, r: Next r
    Application.Calculation = oldCalc: Application.CalculateFullRebuild
    ThisWorkbook.V33CaptureDayTypes: ThisWorkbook.V33CaptureVendors: ThisWorkbook.V33CaptureMonths: ThisWorkbook.V33CaptureSettings
    Application.EnableEvents = prior
    Exit Sub
Failed:
    n = Err.Number: errMsg = Err.Description
    If prepared Then
        On Error GoTo RollbackFailed
        Application.EnableEvents = False: Application.Calculation = xlCalculationManual
        ThisWorkbook.Names("V33GeneratedYear").RefersTo = "=" & oldYear
        cfg.Range("B1").Formula = oldB1: cfg.Range("B15").Formula = oldB15
        For m = 1 To 12
            ThisWorkbook.Worksheets(CStr(m) & "월").Range("A1:M" & (endRows(m) + 4)).Formula2 = snapshots(m)
        Next m
        If led.ListObjects("V33Ledger").Range.Rows.Count <> tableRows Then led.ListObjects("V33Ledger").Resize led.Range("A1:Q" & tableRows)
        led.Range("A2:Q" & ledgerLast).Formula2 = ledgerSnapshot
        Application.CalculateFullRebuild
        ThisWorkbook.V33CaptureDayTypes: ThisWorkbook.V33CaptureVendors: ThisWorkbook.V33CaptureMonths: ThisWorkbook.V33CaptureSettings
    End If
    Application.Calculation = oldCalc: Application.EnableEvents = prior
    Err.Raise n, "V33ApplyReset", errMsg
RollbackFailed:
    errMsg = errMsg & " / rollback: " & Err.Description
    Application.Calculation = oldCalc: Application.EnableEvents = prior
    Err.Raise 5, "V33ApplyReset", errMsg
End Sub

Public Function V33TestRollback(ByVal requestedYear As Long, ByVal month As Long) As Boolean
    On Error GoTo ExpectedFailure
    V33ApplyReset requestedYear, True, month
    Exit Function
ExpectedFailure:
    V33TestRollback = (InStr(1, Err.Description, "Injected reset failure", vbBinaryCompare) > 0 And InStr(1, Err.Description, "rollback:", vbBinaryCompare) = 0)
End Function
