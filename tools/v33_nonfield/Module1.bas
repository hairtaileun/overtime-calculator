Option Explicit
Public Function V33GeneratedYearValue() As Long
    V33GeneratedYearValue = CLng(Evaluate(ThisWorkbook.names("V33GeneratedYear").RefersTo))
End Function

Public Function V33LedgerLast(ByVal sh As Worksheet) As Long
    Dim i As Long, r As Long
    V33LedgerLast = sh.ListObjects("V33Ledger").Range.Rows.Count
    For i = 1 To 17
        If i <= 14 Or i = 17 Then
            If Not IsEmpty(sh.Cells(sh.Rows.Count, i).Value2) Or sh.Cells(sh.Rows.Count, i).HasFormula Then
                r = sh.Rows.Count
            Else
                r = sh.Cells(sh.Rows.Count, i).End(xlUp).Row
            End If
            If r > V33LedgerLast Then V33LedgerLast = r
        End If
    Next i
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
        j = "V33M" & m & "J": k = "V33M" & m & "K": dt = "V33M" & m & "A"
        If m > 1 Then pieces = pieces & ","
        guard = "(" & dt & ">0)*(" & dt & "*1=" & dt & ")*(INT(" & dt & ")=" & dt & ")*(YEAR(" & dt & ")=V33GeneratedYear)*(MONTH(" & dt & ")=" & m & ")*(" & k & "<>"""")*(" & k & "*1=" & k & ")*(" & k & ">=0)*(INT(" & k & ")=" & k & ")"
        pieces = pieces & "SUMPRODUCT(--IFERROR((" & j & "&"""")=(" & a & "&""""),FALSE),IFERROR(" & guard & ",0),IFERROR(" & k & "*1,0))"
    Next m
    sh.Cells(r, 15).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(OR(LEN(TRIM(SUBSTITUTE(" & a & ",CHAR(160),"" "")))=0,LEN(" & a & ")>255),""사용처 오류"",IF(SUMPRODUCT(--IFERROR((V33Vendors&"""")=(" & a & "&""""),FALSE))<>1,""중복"",SUM(" & pieces & ")))),""사용처 오류"")"
    sh.Cells(r, 16).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(COUNT(O" & r & ")<>1,O" & r & ",IF(OR(COUNTA(B" & r & ":N" & r & ")<>COUNT(B" & r & ":N" & r & "),MIN(B" & r & ":N" & r & ")<0),""금액 오류"",SUM(B" & r & ":N" & r & ")-O" & r & "))),""금액 오류"")"
End Sub

Public Sub RegenerateAllMonthB()
    Dim y As Variant
    y = ThisWorkbook.Worksheets("설정").Range("B1").Value2
    If IsError(y) Or IsEmpty(y) Then GoTo InvalidYear
    If VarType(y) = vbString Or VarType(y) = vbBoolean Or Not IsNumeric(y) Then GoTo InvalidYear
    If y < 1901 Or y > 9998 Or y <> Fix(y) Then GoTo InvalidYear
    V33RequestReset CLng(y)
    Exit Sub
InvalidYear:
    MsgBox "기준년도는 1901~9998 정수로 입력하세요.", vbExclamation, "기준년도 재생성"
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
    ThisWorkbook.V33FlushPending True
    If requestedYear < 1901 Or requestedYear > 9998 Then Err.Raise 5, , "Invalid year"
    prior = Application.EnableEvents: oldCalc = Application.Calculation
    On Error GoTo Failed
    Set cfg = ThisWorkbook.Worksheets("설정"): Set led = ThisWorkbook.Worksheets("급량")
    If cfg.ProtectContents Or led.ProtectContents Then Err.Raise 5, , "재생성 대상 시트가 보호되어 있습니다."
    oldYear = V33GeneratedYearValue(): oldB1 = cfg.Range("B1").Formula: oldB15 = cfg.Range("B16").Formula
    For m = 1 To 12
        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
        If sh.ProtectContents Then Err.Raise 5, , "재생성 대상 시트가 보호되어 있습니다."
        Select Case m
            Case 2: lastRow = 30
            Case 4, 6, 9, 11: lastRow = 31
            Case Else: lastRow = 32
        End Select
        endRows(m) = lastRow
        snapshots(m) = V33TypedSnapshot(sh.Range("A1:M" & (lastRow + 4)))
    Next m
    ledgerLast = V33LedgerLast(led): tableRows = led.ListObjects("V33Ledger").Range.Rows.Count
    ledgerSnapshot = V33TypedSnapshot(led.Range("A2:Q" & ledgerLast))
    prepared = True
    Application.EnableEvents = False: Application.Calculation = xlCalculationManual
    ThisWorkbook.names("V33GeneratedYear").RefersTo = "=" & requestedYear
    cfg.Range("B1").Value2 = requestedYear: cfg.Range("B16").Formula = "=V33GeneratedYear"
    holidays = "|0101|0208|0209|0301|0503|0505|0513|0719|0816|0914|0915|0916|1004|1011|1227|"
    For m = 1 To 12
        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월"): lastRow = endRows(m)
        sh.Range("C2:D" & lastRow & ",I2:K" & lastRow).ClearContents
        V33RestoreMonth sh, m, lastRow
        For r = 2 To lastRow
            dt = DateSerial(requestedYear, m, r - 1): key = Format(dt, "mmdd")
            If month(dt) <> m Then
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
    If ledgerLast > tableRows Then V33LedgerPresentation led, ledgerLast
    V33CalculateWorkbook
    Application.Calculation = oldCalc
    If Day(DateSerial(oldYear, 3, 0)) <> Day(DateSerial(requestedYear, 3, 0)) Then V33RefreshFebruaryGrid
    ThisWorkbook.V33CaptureVendors: ThisWorkbook.V33CaptureMonths: ThisWorkbook.V33CaptureSettings
    Application.EnableEvents = prior
    Exit Sub
Failed:
    n = Err.Number: errMsg = Err.Description
    If prepared Then
        On Error GoTo RollbackFailed
        Application.EnableEvents = False: Application.Calculation = xlCalculationManual
        ThisWorkbook.names("V33GeneratedYear").RefersTo = "=" & oldYear
        cfg.Range("B1").Formula = oldB1: cfg.Range("B16").Formula = oldB15
        For m = 1 To 12
            ThisWorkbook.Worksheets(CStr(m) & "월").Range("A1:M" & (endRows(m) + 4)).Formula2 = snapshots(m)
        Next m
        If led.ListObjects("V33Ledger").Range.Rows.Count <> tableRows Then led.ListObjects("V33Ledger").Resize led.Range("A1:Q" & tableRows)
        led.Range("A2:Q" & ledgerLast).Formula2 = ledgerSnapshot
        V33CalculateWorkbook
    V33RefreshFebruaryGrid
        ThisWorkbook.V33CaptureVendors: ThisWorkbook.V33CaptureMonths: ThisWorkbook.V33CaptureSettings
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

Public Sub V33RestoreMonth(ByVal sh As Worksheet, ByVal m As Long, ByVal lastRow As Long)
    Dim r As Long, f As String
    sh.Range("E2:E" & lastRow).Formula2R1C1 = "=IF(RC2=""평일"",TIME(1,0,0),0)"
    Select Case m
        Case 1
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>1,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>1,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>1,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-0)),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F33),M1))"
            V33EnsureFormula sh.Range("F33"), "=SUM(F2:F32)"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H32),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F33))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))-H33))"
            V33EnsureFormula sh.Range("F35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F33-$M$1))"
            V33EnsureFormula sh.Range("H35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H32)-H33))"
            V33EnsureFormula sh.Range("E36"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F36"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M1A>0)*(V33M1A*1=V33M1A)*(INT(V33M1A)=V33M1A)*(YEAR(V33M1A)=V33GeneratedYear)*(MONTH(V33M1A)=1)*(V33M1B=""휴일"")*(V33M1C<>"""")*(V33M1C*1=V33M1C)*(V33M1C>=0)*(V33M1C<1)*(ABS(V33M1C*1440-ROUND(V33M1C*1440,0))<0.0000001)*(((V33M1D="""")+((V33M1D>V33M1C)*(V33M1" & _
            "D*1=V33M1D)*(V33M1D<1)*(ABS(V33M1D*1440-ROUND(V33M1D*1440,0))<0.0000001)))>0)*(V33M1E<>"""")*(V33M1E*1=V33M1E)*(V33M1E>=0)*(V33M1E<1)*(ABS(V33M1E*1440-ROUND(V33M1E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H36"), "=SUM(G2:H32)"
        Case 2
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>2,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>2,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>2,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F31),M1))"
            V33EnsureFormula sh.Range("F31"), "=SUM(F2:F30)"
            V33EnsureFormula sh.Range("H31"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H30),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('1월'!$H$33))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F32"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F31))"
            V33EnsureFormula sh.Range("H32"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('1월'!$H$33))),MAX(0,VALUE(설정!$B$7)))-H31))"
            V33EnsureFormula sh.Range("F33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F31-$M$1))"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H30)-H31))"
            V33EnsureFormula sh.Range("E34"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F34"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M2A>0)*(V33M2A*1=V33M2A)*(INT(V33M2A)=V33M2A)*(YEAR(V33M2A)=V33GeneratedYear)*(MONTH(V33M2A)=2)*(V33M2B=""휴일"")*(V33M2C<>"""")*(V33M2C*1=V33M2C)*(V33M2C>=0)*(V33M2C<1)*(ABS(V33M2C*1440-ROUND(V33M2C*1440,0))<0.0000001)*(((V33M2D="""")+((V33M2D>V33M2C)*(V33M2" & _
            "D*1=V33M2D)*(V33M2D<1)*(ABS(V33M2D*1440-ROUND(V33M2D*1440,0))<0.0000001)))>0)*(V33M2E<>"""")*(V33M2E*1=V33M2E)*(V33M2E>=0)*(V33M2E<1)*(ABS(V33M2E*1440-ROUND(V33M2E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H34"), "=SUM(G2:H30)"
        Case 3
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>3,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>3,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>3,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("L1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기상한"",""분기상한""),IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""))"
            V33EnsureFormula sh.Range("M1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8)))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(M" & _
            "AX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))"
            V33EnsureFormula sh.Range("L2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""1월"",""1월""),IF(설정!$B$10=""예"",""1월"",""월인정시간""))"
            V33EnsureFormula sh.Range("M2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'1월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'1월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'1월'!$H$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설" & _
            "정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))"
            V33EnsureFormula sh.Range("L3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""2월"",""2월""),IF(설정!$B$10=""예"",""2월"",""""))"
            V33EnsureFormula sh.Range("M3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'2월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'2월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'2월'!$H$31),""""))"
            V33EnsureFormula sh.Range("L4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""3월"",""3월""),IF(설정!$B$10=""예"",""3월"",""""))"
            V33EnsureFormula sh.Range("M4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))),IF" & _
            "(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상""" & _
            ",설정!$B$14<>""정상""),""설정 오류"",$H$33),""""))"
            V33EnsureFormula sh.Range("L5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초근합계"",""분기초근합계""),IF(설정!$B$10=""예"",""분기급량합계"",""""))"
            V33EnsureFormula sh.Range("M5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('1월'!$M$2,'2월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VA" & _
            "LUE(설정!$B$3))/24)))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('1월'!$M$2,'2월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$" & _
            "3))/24))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('1월'!$H$33,'2월'!$H$31,$H$33)),""""))"
            V33EnsureFormula sh.Range("L6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기미달"",""분기미달""),IF(설정!$B$10=""예"",""분기급량미달"",""""))"
            V33EnsureFormula sh.Range("M6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('1월'!$M$2,'2월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'" & _
            "!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('1월'!$M$2,'2월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$" & _
            "M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('1월'!$H$33,'2월'!$H$31,$H$33))),""""))"
            V33EnsureFormula sh.Range("L7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초과"",""분기초과""),IF(설정!$B$10=""예"",""분기급량초과"",""""))"
            V33EnsureFormula sh.Range("M7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'1월'!$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'2월'!$F$31),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'3월'!$F$33),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24)),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'1월'!$F$3" & _
            "3),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'2월'!$F$31),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'3월'!$F$33),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('1월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('2월'!$G$2:$H$30),MAX(0,VALUE(설정!$B$7))),MIN(SUM('3월'!" & _
            "$G$2:$H$32),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""))"
            V33EnsureFormula sh.Range("L8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""),IF(설정!$B$10=""예"",""월상한시간"",""""))"
            V33EnsureFormula sh.Range("M8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$" & _
            "15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""))"
            V33EnsureFormula sh.Range("L9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""1월"",""월인정시간""),IF(설정!$B$10=""예"",""월인정시간"",""""))"
            V33EnsureFormula sh.Range("M9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'1월'!$H$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3)" & _
            ")/24))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""))"
            V33EnsureFormula sh.Range("L10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""2월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'2월'!$H$31),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""3월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",$H$33),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량합계"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('1월'!$H$33,'2월'!$H$31,$H$33)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량미달"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('1월'!$H$33,'2월'!$H$31,$H$33))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량초과"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('1월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('2월'!$G$2:$H$30),MAX(0,VALUE(설정!$B$7))),MIN(SUM('3월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월상한시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월인정시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('1월'!$M$2,'2월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("F33"), "=SUM(F2:F32)"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H32),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('1월'!$H$33,'2월'!$H$31))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))-F33))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('1월'!$H$33,'2월'!$H$31))),MAX(0,VALUE(설정!$B$7)))-H33))"
            V33EnsureFormula sh.Range("F35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F33-INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))))"
            V33EnsureFormula sh.Range("H35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H32)-H33))"
            V33EnsureFormula sh.Range("E36"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F36"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M3A>0)*(V33M3A*1=V33M3A)*(INT(V33M3A)=V33M3A)*(YEAR(V33M3A)=V33GeneratedYear)*(MONTH(V33M3A)=3)*(V33M3B=""휴일"")*(V33M3C<>"""")*(V33M3C*1=V33M3C)*(V33M3C>=0)*(V33M3C<1)*(ABS(V33M3C*1440-ROUND(V33M3C*1440,0))<0.0000001)*(((V33M3D="""")+((V33M3D>V33M3C)*(V33M3" & _
            "D*1=V33M3D)*(V33M3D<1)*(ABS(V33M3D*1440-ROUND(V33M3D*1440,0))<0.0000001)))>0)*(V33M3E<>"""")*(V33M3E*1=V33M3E)*(V33M3E>=0)*(V33M3E<1)*(ABS(V33M3E*1440-ROUND(V33M3E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H36"), "=SUM(G2:H32)"
        Case 4
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>4,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>4,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>4,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-0)),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F32),M1))"
            V33EnsureFormula sh.Range("F32"), "=SUM(F2:F31)"
            V33EnsureFormula sh.Range("H32"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H31),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F32))"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))-H32))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F32-$M$1))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H31)-H32))"
            V33EnsureFormula sh.Range("E35"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F35"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M4A>0)*(V33M4A*1=V33M4A)*(INT(V33M4A)=V33M4A)*(YEAR(V33M4A)=V33GeneratedYear)*(MONTH(V33M4A)=4)*(V33M4B=""휴일"")*(V33M4C<>"""")*(V33M4C*1=V33M4C)*(V33M4C>=0)*(V33M4C<1)*(ABS(V33M4C*1440-ROUND(V33M4C*1440,0))<0.0000001)*(((V33M4D="""")+((V33M4D>V33M4C)*(V33M4" & _
            "D*1=V33M4D)*(V33M4D<1)*(ABS(V33M4D*1440-ROUND(V33M4D*1440,0))<0.0000001)))>0)*(V33M4E<>"""")*(V33M4E*1=V33M4E)*(V33M4E>=0)*(V33M4E<1)*(ABS(V33M4E*1440-ROUND(V33M4E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H35"), "=SUM(G2:H31)"
        Case 5
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>5,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>5,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>5,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F33),M1))"
            V33EnsureFormula sh.Range("F33"), "=SUM(F2:F32)"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H32),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('4월'!$H$32))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F33))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('4월'!$H$32))),MAX(0,VALUE(설정!$B$7)))-H33))"
            V33EnsureFormula sh.Range("F35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F33-$M$1))"
            V33EnsureFormula sh.Range("H35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H32)-H33))"
            V33EnsureFormula sh.Range("E36"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F36"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M5A>0)*(V33M5A*1=V33M5A)*(INT(V33M5A)=V33M5A)*(YEAR(V33M5A)=V33GeneratedYear)*(MONTH(V33M5A)=5)*(V33M5B=""휴일"")*(V33M5C<>"""")*(V33M5C*1=V33M5C)*(V33M5C>=0)*(V33M5C<1)*(ABS(V33M5C*1440-ROUND(V33M5C*1440,0))<0.0000001)*(((V33M5D="""")+((V33M5D>V33M5C)*(V33M5" & _
            "D*1=V33M5D)*(V33M5D<1)*(ABS(V33M5D*1440-ROUND(V33M5D*1440,0))<0.0000001)))>0)*(V33M5E<>"""")*(V33M5E*1=V33M5E)*(V33M5E>=0)*(V33M5E<1)*(ABS(V33M5E*1440-ROUND(V33M5E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H36"), "=SUM(G2:H32)"
        Case 6
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>6,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>6,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>6,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("L1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기상한"",""분기상한""),IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""))"
            V33EnsureFormula sh.Range("M1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8)))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(M" & _
            "AX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))"
            V33EnsureFormula sh.Range("L2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""4월"",""4월""),IF(설정!$B$10=""예"",""4월"",""월인정시간""))"
            V33EnsureFormula sh.Range("M2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'4월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'4월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'4월'!$H$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설" & _
            "정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))"
            V33EnsureFormula sh.Range("L3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""5월"",""5월""),IF(설정!$B$10=""예"",""5월"",""""))"
            V33EnsureFormula sh.Range("M3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'5월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'5월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'5월'!$H$33),""""))"
            V33EnsureFormula sh.Range("L4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""6월"",""6월""),IF(설정!$B$10=""예"",""6월"",""""))"
            V33EnsureFormula sh.Range("M4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))),IF" & _
            "(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상""" & _
            ",설정!$B$14<>""정상""),""설정 오류"",$H$32),""""))"
            V33EnsureFormula sh.Range("L5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초근합계"",""분기초근합계""),IF(설정!$B$10=""예"",""분기급량합계"",""""))"
            V33EnsureFormula sh.Range("M5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('4월'!$M$2,'5월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VA" & _
            "LUE(설정!$B$3))/24)))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('4월'!$M$2,'5월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$" & _
            "3))/24))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('4월'!$H$32,'5월'!$H$33,$H$32)),""""))"
            V33EnsureFormula sh.Range("L6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기미달"",""분기미달""),IF(설정!$B$10=""예"",""분기급량미달"",""""))"
            V33EnsureFormula sh.Range("M6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('4월'!$M$2,'5월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'" & _
            "!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('4월'!$M$2,'5월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$" & _
            "M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('4월'!$H$32,'5월'!$H$33,$H$32))),""""))"
            V33EnsureFormula sh.Range("L7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초과"",""분기초과""),IF(설정!$B$10=""예"",""분기급량초과"",""""))"
            V33EnsureFormula sh.Range("M7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'4월'!$F$32),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'5월'!$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'6월'!$F$32),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24)),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'4월'!$F$3" & _
            "2),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'5월'!$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'6월'!$F$32),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('4월'!$G$2:$H$31),MAX(0,VALUE(설정!$B$7))),MIN(SUM('5월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('6월'!" & _
            "$G$2:$H$31),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""))"
            V33EnsureFormula sh.Range("L8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""),IF(설정!$B$10=""예"",""월상한시간"",""""))"
            V33EnsureFormula sh.Range("M8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$" & _
            "15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""))"
            V33EnsureFormula sh.Range("L9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""4월"",""월인정시간""),IF(설정!$B$10=""예"",""월인정시간"",""""))"
            V33EnsureFormula sh.Range("M9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'4월'!$H$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3)" & _
            ")/24))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""))"
            V33EnsureFormula sh.Range("L10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""5월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'5월'!$H$33),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""6월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",$H$32),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량합계"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('4월'!$H$32,'5월'!$H$33,$H$32)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량미달"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('4월'!$H$32,'5월'!$H$33,$H$32))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량초과"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('4월'!$G$2:$H$31),MAX(0,VALUE(설정!$B$7))),MIN(SUM('5월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('6월'!$G$2:$H$31),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월상한시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월인정시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('4월'!$M$2,'5월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("F32"), "=SUM(F2:F31)"
            V33EnsureFormula sh.Range("H32"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H31),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('4월'!$H$32,'5월'!$H$33))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))-F32))"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('4월'!$H$32,'5월'!$H$33))),MAX(0,VALUE(설정!$B$7)))-H32))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F32-INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H31)-H32))"
            V33EnsureFormula sh.Range("E35"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F35"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M6A>0)*(V33M6A*1=V33M6A)*(INT(V33M6A)=V33M6A)*(YEAR(V33M6A)=V33GeneratedYear)*(MONTH(V33M6A)=6)*(V33M6B=""휴일"")*(V33M6C<>"""")*(V33M6C*1=V33M6C)*(V33M6C>=0)*(V33M6C<1)*(ABS(V33M6C*1440-ROUND(V33M6C*1440,0))<0.0000001)*(((V33M6D="""")+((V33M6D>V33M6C)*(V33M6" & _
            "D*1=V33M6D)*(V33M6D<1)*(ABS(V33M6D*1440-ROUND(V33M6D*1440,0))<0.0000001)))>0)*(V33M6E<>"""")*(V33M6E*1=V33M6E)*(V33M6E>=0)*(V33M6E<1)*(ABS(V33M6E*1440-ROUND(V33M6E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H35"), "=SUM(G2:H31)"
        Case 7
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>7,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>7,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>7,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-0)),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F33),M1))"
            V33EnsureFormula sh.Range("F33"), "=SUM(F2:F32)"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H32),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F33))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))-H33))"
            V33EnsureFormula sh.Range("F35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F33-$M$1))"
            V33EnsureFormula sh.Range("H35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H32)-H33))"
            V33EnsureFormula sh.Range("E36"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F36"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M7A>0)*(V33M7A*1=V33M7A)*(INT(V33M7A)=V33M7A)*(YEAR(V33M7A)=V33GeneratedYear)*(MONTH(V33M7A)=7)*(V33M7B=""휴일"")*(V33M7C<>"""")*(V33M7C*1=V33M7C)*(V33M7C>=0)*(V33M7C<1)*(ABS(V33M7C*1440-ROUND(V33M7C*1440,0))<0.0000001)*(((V33M7D="""")+((V33M7D>V33M7C)*(V33M7" & _
            "D*1=V33M7D)*(V33M7D<1)*(ABS(V33M7D*1440-ROUND(V33M7D*1440,0))<0.0000001)))>0)*(V33M7E<>"""")*(V33M7E*1=V33M7E)*(V33M7E>=0)*(V33M7E<1)*(ABS(V33M7E*1440-ROUND(V33M7E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H36"), "=SUM(G2:H32)"
        Case 8
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>8,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>8,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>8,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F33),M1))"
            V33EnsureFormula sh.Range("F33"), "=SUM(F2:F32)"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H32),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('7월'!$H$33))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F33))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('7월'!$H$33))),MAX(0,VALUE(설정!$B$7)))-H33))"
            V33EnsureFormula sh.Range("F35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F33-$M$1))"
            V33EnsureFormula sh.Range("H35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H32)-H33))"
            V33EnsureFormula sh.Range("E36"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F36"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M8A>0)*(V33M8A*1=V33M8A)*(INT(V33M8A)=V33M8A)*(YEAR(V33M8A)=V33GeneratedYear)*(MONTH(V33M8A)=8)*(V33M8B=""휴일"")*(V33M8C<>"""")*(V33M8C*1=V33M8C)*(V33M8C>=0)*(V33M8C<1)*(ABS(V33M8C*1440-ROUND(V33M8C*1440,0))<0.0000001)*(((V33M8D="""")+((V33M8D>V33M8C)*(V33M8" & _
            "D*1=V33M8D)*(V33M8D<1)*(ABS(V33M8D*1440-ROUND(V33M8D*1440,0))<0.0000001)))>0)*(V33M8E<>"""")*(V33M8E*1=V33M8E)*(V33M8E>=0)*(V33M8E<1)*(ABS(V33M8E*1440-ROUND(V33M8E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H36"), "=SUM(G2:H32)"
        Case 9
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>9,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF(" & _
            "AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME" & _
            "(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,RO" & _
            "W()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>9,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>9,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0," & _
            "INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())<" & _
            ">"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0))" & _
            ",1,0),0)),0)"
            V33EnsureFormula sh.Range("L1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기상한"",""분기상한""),IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""))"
            V33EnsureFormula sh.Range("M1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8)))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(M" & _
            "AX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))"
            V33EnsureFormula sh.Range("L2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""7월"",""7월""),IF(설정!$B$10=""예"",""7월"",""월인정시간""))"
            V33EnsureFormula sh.Range("M2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'7월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'7월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'7월'!$H$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설" & _
            "정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))"
            V33EnsureFormula sh.Range("L3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""8월"",""8월""),IF(설정!$B$10=""예"",""8월"",""""))"
            V33EnsureFormula sh.Range("M3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'8월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'8월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'8월'!$H$33),""""))"
            V33EnsureFormula sh.Range("L4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""9월"",""9월""),IF(설정!$B$10=""예"",""9월"",""""))"
            V33EnsureFormula sh.Range("M4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))),IF" & _
            "(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상""" & _
            ",설정!$B$14<>""정상""),""설정 오류"",$H$32),""""))"
            V33EnsureFormula sh.Range("L5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초근합계"",""분기초근합계""),IF(설정!$B$10=""예"",""분기급량합계"",""""))"
            V33EnsureFormula sh.Range("M5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('7월'!$M$2,'8월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VA" & _
            "LUE(설정!$B$3))/24)))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('7월'!$M$2,'8월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$" & _
            "3))/24))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('7월'!$H$33,'8월'!$H$33,$H$32)),""""))"
            V33EnsureFormula sh.Range("L6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기미달"",""분기미달""),IF(설정!$B$10=""예"",""분기급량미달"",""""))"
            V33EnsureFormula sh.Range("M6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('7월'!$M$2,'8월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'" & _
            "!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('7월'!$M$2,'8월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$" & _
            "M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('7월'!$H$33,'8월'!$H$33,$H$32))),""""))"
            V33EnsureFormula sh.Range("L7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초과"",""분기초과""),IF(설정!$B$10=""예"",""분기급량초과"",""""))"
            V33EnsureFormula sh.Range("M7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'7월'!$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'8월'!$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'9월'!$F$32),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24)),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'7월'!$F$3" & _
            "3),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'8월'!$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'9월'!$F$32),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('7월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('8월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('9월'!" & _
            "$G$2:$H$31),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""))"
            V33EnsureFormula sh.Range("L8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""),IF(설정!$B$10=""예"",""월상한시간"",""""))"
            V33EnsureFormula sh.Range("M8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$" & _
            "15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""))"
            V33EnsureFormula sh.Range("L9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""7월"",""월인정시간""),IF(설정!$B$10=""예"",""월인정시간"",""""))"
            V33EnsureFormula sh.Range("M9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'7월'!$H$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3)" & _
            ")/24))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""))"
            V33EnsureFormula sh.Range("L10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""8월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'8월'!$H$33),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""9월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",$H$32),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량합계"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('7월'!$H$33,'8월'!$H$33,$H$32)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량미달"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('7월'!$H$33,'8월'!$H$33,$H$32))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량초과"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('7월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('8월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('9월'!$G$2:$H$31),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월상한시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월인정시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$32),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('7월'!$M$2,'8월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("F32"), "=SUM(F2:F31)"
            V33EnsureFormula sh.Range("H32"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H31),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('7월'!$H$33,'8월'!$H$33))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))-F32))"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('7월'!$H$33,'8월'!$H$33))),MAX(0,VALUE(설정!$B$7)))-H32))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F32-INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H31)-H32))"
            V33EnsureFormula sh.Range("E35"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F35"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M9A>0)*(V33M9A*1=V33M9A)*(INT(V33M9A)=V33M9A)*(YEAR(V33M9A)=V33GeneratedYear)*(MONTH(V33M9A)=9)*(V33M9B=""휴일"")*(V33M9C<>"""")*(V33M9C*1=V33M9C)*(V33M9C>=0)*(V33M9C<1)*(ABS(V33M9C*1440-ROUND(V33M9C*1440,0))<0.0000001)*(((V33M9D="""")+((V33M9D>V33M9C)*(V33M9" & _
            "D*1=V33M9D)*(V33M9D<1)*(ABS(V33M9D*1440-ROUND(V33M9D*1440,0))<0.0000001)))>0)*(V33M9E<>"""")*(V33M9E*1=V33M9E)*(V33M9E>=0)*(V33M9E<1)*(ABS(V33M9E*1440-ROUND(V33M9E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H35"), "=SUM(G2:H31)"
        Case 10
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>10,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF" & _
            "(AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIM" & _
            "E(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,R" & _
            "OW()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>10,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>10,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0)" & _
            "),1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-0)),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F33),M1))"
            V33EnsureFormula sh.Range("F33"), "=SUM(F2:F32)"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H32),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F33))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-0)),MAX(0,VALUE(설정!$B$7)))-H33))"
            V33EnsureFormula sh.Range("F35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F33-$M$1))"
            V33EnsureFormula sh.Range("H35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H32)-H33))"
            V33EnsureFormula sh.Range("E36"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F36"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M10A>0)*(V33M10A*1=V33M10A)*(INT(V33M10A)=V33M10A)*(YEAR(V33M10A)=V33GeneratedYear)*(MONTH(V33M10A)=10)*(V33M10B=""휴일"")*(V33M10C<>"""")*(V33M10C*1=V33M10C)*(V33M10C>=0)*(V33M10C<1)*(ABS(V33M10C*1440-ROUND(V33M10C*1440,0))<0.0000001)*(((V33M10D="""")+((V33M" & _
            "10D>V33M10C)*(V33M10D*1=V33M10D)*(V33M10D<1)*(ABS(V33M10D*1440-ROUND(V33M10D*1440,0))<0.0000001)))>0)*(V33M10E<>"""")*(V33M10E*1=V33M10E)*(V33M10E>=0)*(V33M10E<1)*(ABS(V33M10E*1440-ROUND(V33M10E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H36"), "=SUM(G2:H32)"
        Case 11
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>11,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF" & _
            "(AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIM" & _
            "E(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,R" & _
            "OW()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>11,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>11,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0)" & _
            "),1,0),0)),0)"
            V33EnsureFormula sh.Range("M1"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))"
            V33EnsureFormula sh.Range("M2"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,F32),M1))"
            V33EnsureFormula sh.Range("F32"), "=SUM(F2:F31)"
            V33EnsureFormula sh.Range("H32"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H31),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('10월'!$H$33))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,$M$1-F32))"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('10월'!$H$33))),MAX(0,VALUE(설정!$B$7)))-H32))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F32-$M$1))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H31)-H32))"
            V33EnsureFormula sh.Range("E35"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F35"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M11A>0)*(V33M11A*1=V33M11A)*(INT(V33M11A)=V33M11A)*(YEAR(V33M11A)=V33GeneratedYear)*(MONTH(V33M11A)=11)*(V33M11B=""휴일"")*(V33M11C<>"""")*(V33M11C*1=V33M11C)*(V33M11C>=0)*(V33M11C<1)*(ABS(V33M11C*1440-ROUND(V33M11C*1440,0))<0.0000001)*(((V33M11D="""")+((V33M" & _
            "11D>V33M11C)*(V33M11D*1=V33M11D)*(V33M11D<1)*(ABS(V33M11D*1440-ROUND(V33M11D*1440,0))<0.0000001)))>0)*(V33M11E<>"""")*(V33M11E*1=V33M11E)*(V33M11E>=0)*(V33M11E<1)*(ABS(V33M11E*1440-ROUND(V33M11E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H35"), "=SUM(G2:H31)"
        Case 12
            sh.Range("F2:F" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>12,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($C:$C,ROW())="""",INDEX($D:$D,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(설정!$B$6=""아니오"",MIN(설정!$B$2*60,MAX(0,IF" & _
            "(AND(설정!$B$12=""예"",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)<60),0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0))))/1440,0),MIN(설정!$B$2*60,IF(설정!$B$12=""예"",MAX(0,IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIM" & _
            "E(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5,TIME(9,0,0))-MAX(INDEX($C:$C,ROW()),설정!$B$4))*1440,0))+MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),IF(MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,R" & _
            "OW()),설정!$B$4,TIME(18,0,0)))*1440,0))>=60,MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4,TIME(18,0,0)))*1440,0)),0))-ROUND(INDEX($E:$E,ROW())*1440,0)),MAX(0,ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)-540)))/1440)),0)"
            sh.Range("G2:G" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>12,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""휴일"",IF(AND(설정!$B$6=""아니오"",INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",ROUND((MIN(INDEX($D:$D,ROW()),설정!$B$5)-MAX(INDEX($C:$C,ROW()),설정!$B$4)-INDEX($E:$E,ROW()))*1440,0)>=60),1,0),IF(AND(INDEX($C:$C,ROW())<>"""",INDEX($C:$C,ROW())<=TIME(8,0,0)),1,0))),0)"
            sh.Range("H2:H" & lastRow).Formula2 = "=IFERROR(IF(OR(OR(INDEX($A:$A,ROW())="""",COUNT(INDEX($A:$A,ROW()))<>1,INDEX($A:$A,ROW())<>INT(INDEX($A:$A,ROW())),YEAR(INDEX($A:$A,ROW()))<>V33GeneratedYear,MONTH(INDEX($A:$A,ROW()))<>12,AND(INDEX($B:$B,ROW())<>""평일"",INDEX($B:$B,ROW())<>""휴일""),AND(INDEX($C:$C,ROW())<>"""",OR(COUNT(INDEX($C:$C,ROW()))<>1,INDEX($C:$C,ROW())<0" & _
            ",INDEX($C:$C,ROW())>=1,ABS(INDEX($C:$C,ROW())*1440-ROUND(INDEX($C:$C,ROW())*1440,0))>=0.0000001)),AND(INDEX($D:$D,ROW())<>"""",OR(COUNT(INDEX($D:$D,ROW()))<>1,INDEX($D:$D,ROW())<0,INDEX($D:$D,ROW())>=1,ABS(INDEX($D:$D,ROW())*1440-ROUND(INDEX($D:$D,ROW())*1440,0))>=0.0000001)),AND(INDEX($C:$C,ROW())<>"""",INDEX($D:$D,ROW())" & _
            "<>"""",INDEX($D:$D,ROW())<=INDEX($C:$C,ROW())),COUNT(INDEX($E:$E,ROW()))<>1,INDEX($E:$E,ROW())<0,INDEX($E:$E,ROW())>=1,ABS(INDEX($E:$E,ROW())*1440-ROUND(INDEX($E:$E,ROW())*1440,0))>=0.0000001),INDEX($A:$A,ROW())="""",설정!$B$13<>""정상""),0,IF(INDEX($B:$B,ROW())=""평일"",IF(AND(INDEX($D:$D,ROW())<>"""",INDEX($D:$D,ROW())>=TIME(19,0,0)" & _
            "),1,0),0)),0)"
            V33EnsureFormula sh.Range("L1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기상한"",""분기상한""),IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""))"
            V33EnsureFormula sh.Range("M1"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$8)))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(M" & _
            "AX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))"
            V33EnsureFormula sh.Range("L2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""10월"",""10월""),IF(설정!$B$10=""예"",""10월"",""월인정시간""))"
            V33EnsureFormula sh.Range("M2"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'10월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'10월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'10월'!$H$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상"")" & _
            ",""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))"
            V33EnsureFormula sh.Range("L3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""11월"",""11월""),IF(설정!$B$10=""예"",""11월"",""""))"
            V33EnsureFormula sh.Range("M3"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'11월'!$M$2),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",'11월'!$M$2)),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'11월'!$H$32),""""))"
            V33EnsureFormula sh.Range("L4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""12월"",""12월""),IF(설정!$B$10=""예"",""12월"",""""))"
            V33EnsureFormula sh.Range("M4"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))," & _
            "IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>" & _
            """정상"",설정!$B$14<>""정상""),""설정 오류"",$H$33),""""))"
            V33EnsureFormula sh.Range("L5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초근합계"",""분기초근합계""),IF(설정!$B$10=""예"",""분기급량합계"",""""))"
            V33EnsureFormula sh.Range("M5"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('10월'!$M$2,'11월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(" & _
            "0,VALUE(설정!$B$3))/24)))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",SUM('10월'!$M$2,'11월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALU" & _
            "E(설정!$B$3))/24))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('10월'!$H$33,'11월'!$H$32,$H$33)),""""))"
            V33EnsureFormula sh.Range("L6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기미달"",""분기미달""),IF(설정!$B$10=""예"",""분기급량미달"",""""))"
            V33EnsureFormula sh.Range("M6"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('10월'!$M$2,'11월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'" & _
            "11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))))))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,설정!$B$8/24-SUM('10월'!$M$2,'11월'!$M$2,IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM(" & _
            "'10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('10월'!$H$33,'11월'!$H$32,$H$33))),""""))"
            V33EnsureFormula sh.Range("L7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기초과"",""분기초과""),IF(설정!$B$10=""예"",""분기급량초과"",""""))"
            V33EnsureFormula sh.Range("M7"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'10월'!$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'11월'!$F$32),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'12월'!$F$33),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24)),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,SUM(MIN(MAX(0,'10월'!" & _
            "$F$33),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'11월'!$F$32),MAX(0,VALUE(설정!$B$3))/24),MIN(MAX(0,'12월'!$F$33),MAX(0,VALUE(설정!$B$3))/24))-설정!$B$8/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('10월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('11월'!$G$2:$H$31),MAX(0,VALUE(설정!$B$7))),MIN(S" & _
            "UM('12월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""))"
            V33EnsureFormula sh.Range("L8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량상한"",""월상한시간""),IF(설정!$B$10=""예"",""월상한시간"",""""))"
            V33EnsureFormula sh.Range("M8"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,VALUE(설정!$B$9))),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$" & _
            "B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""))"
            V33EnsureFormula sh.Range("L9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""10월"",""월인정시간""),IF(설정!$B$10=""예"",""월인정시간"",""""))"
            V33EnsureFormula sh.Range("M9"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'10월'!$H$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B" & _
            "$3))/24))))),IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""))"
            V33EnsureFormula sh.Range("L10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""11월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M10"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",'11월'!$H$32),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""12월"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M11"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",$H$33),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량합계"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M12"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",SUM('10월'!$H$33,'11월'!$H$32,$H$33)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량미달"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M13"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,설정!$B$9-SUM('10월'!$H$33,'11월'!$H$32,$H$33))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""분기급량초과"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M14"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(MIN(SUM('10월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))),MIN(SUM('11월'!$G$2:$H$31),MAX(0,VALUE(설정!$B$7))),MIN(SUM('12월'!$G$2:$H$32),MAX(0,VALUE(설정!$B$7))))-설정!$B$9)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월상한시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M15"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("L16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",""월인정시간"",""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("M16"), "=IF(설정!$B$11=""예"",IF(설정!$B$10=""예"",IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MIN(MAX(0,$F$33),IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",IF(설정!$B$11=""예"",MIN(MAX(0,VALUE(설정!$B$3))/24,MAX(0,MAX(0,VALUE(설정!$B$8))/24-SUM('10월'!$M$2,'11월'!$M$2))),MAX(0,VALUE(설정!$B$3))/24)))),""""),IF(설정!$B$10=""예"","""",""""))"
            V33EnsureFormula sh.Range("F33"), "=SUM(F2:F32)"
            V33EnsureFormula sh.Range("H33"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MIN(SUM(G2:H32),IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('10월'!$H$33,'11월'!$H$32))),MAX(0,VALUE(설정!$B$7)))))"
            V33EnsureFormula sh.Range("F34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))-F33))"
            V33EnsureFormula sh.Range("H34"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,IF(설정!$B$10=""예"",MIN(MAX(0,VALUE(설정!$B$7)),MAX(0,MAX(0,VALUE(설정!$B$9))-SUM('10월'!$H$33,'11월'!$H$32))),MAX(0,VALUE(설정!$B$7)))-H33))"
            V33EnsureFormula sh.Range("F35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$15<>""정상""),""설정 오류"",MAX(0,F33-INDEX($M$1:$M$18,1+7*(설정!$B$10=""예"")+7*(설정!$B$11=""예""))))"
            V33EnsureFormula sh.Range("H35"), "=IF(OR(설정!$B$13<>""정상"",설정!$B$14<>""정상""),""설정 오류"",MAX(0,SUM(G2:H32)-H33))"
            V33EnsureFormula sh.Range("E36"), "=IF(설정!$B$6=""예"",""휴근"","""")"
            V33EnsureFormula sh.Range("F36"), "=IF(설정!$B$6<>""예"","""",IF(설정!$B$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR((V33M12A>0)*(V33M12A*1=V33M12A)*(INT(V33M12A)=V33M12A)*(YEAR(V33M12A)=V33GeneratedYear)*(MONTH(V33M12A)=12)*(V33M12B=""휴일"")*(V33M12C<>"""")*(V33M12C*1=V33M12C)*(V33M12C>=0)*(V33M12C<1)*(ABS(V33M12C*1440-ROUND(V33M12C*1440,0))<0.0000001)*(((V33M12D="""")+((V33M" & _
            "12D>V33M12C)*(V33M12D*1=V33M12D)*(V33M12D<1)*(ABS(V33M12D*1440-ROUND(V33M12D*1440,0))<0.0000001)))>0)*(V33M12E<>"""")*(V33M12E*1=V33M12E)*(V33M12E>=0)*(V33M12E<1)*(ABS(V33M12E*1440-ROUND(V33M12E*1440,0))<0.0000001),0))))"
            V33EnsureFormula sh.Range("H36"), "=SUM(G2:H32)"
    End Select
End Sub
Private Sub V33EnsureFormula(ByVal c As Range, ByVal f As String)
    If c.HasFormula Then
        If CStr(c.Formula2) = f Then Exit Sub
    End If
    c.Formula2 = f
End Sub

Private Sub V33CalculateWorkbook()
    Dim m As Long
    ThisWorkbook.Worksheets("설정").Calculate
    For m = 1 To 12
        ThisWorkbook.Worksheets(CStr(m) & "월").Calculate
    Next m
    ThisWorkbook.Worksheets("급량").Calculate
End Sub

'========================
' 월별 시트 판별
'========================


'========================
' 설정!C1에 "재생성" 버튼 생성
'========================
Public Sub SetupRegenerateButton()
    Dim ws As Worksheet
    Dim tgt As Range
    Dim btn As Button
    Dim btnName As String

    Set ws = ThisWorkbook.Worksheets("설정")
    Set tgt = ws.Range("C1")

    btnName = "btnRegenerate"

    '기존 버튼 제거
    On Error Resume Next
    ws.Buttons(btnName).Delete
    On Error GoTo 0

    'C1 셀 크기에 맞춰 폼 버튼 생성
    Set btn = ws.Buttons.Add( _
        Left:=tgt.Left, _
        Top:=tgt.Top, _
        Width:=tgt.Width, _
        Height:=tgt.Height _
    )

    With btn
        .name = btnName
        .Caption = "재생성"
        .OnAction = "RegenerateAllMonthB"
    End With
End Sub

'========================
' 버튼 클릭 시 실행: 1~12월 B열 전부 덮어쓰기 + 드롭다운 재적용
'========================


'========================
' B열 드롭다운 재적용
'========================


'========================
' A열 기준으로 B열 전부 덮어쓰기
' - 토/일 => "휴일"
' - 그 외 => "평일"
' - A가 빈칸/해석불가 => B 빈칸
'========================


'========================
' 설정!B1(년도) + A셀(월/일)로 "정확한 날짜" 생성
' - A가 실제 날짜여도 OK(월/일만 추출)
' - A가 "01월 01일" 텍스트여도 OK(공백 유무/한자리도 허용)
'========================


