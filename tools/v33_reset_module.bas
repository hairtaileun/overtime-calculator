Public Sub RegenerateAllMonthB()
    V33RequestReset ThisWorkbook.Worksheets("설정").Range("B15").Value2
End Sub

Public Sub V33RequestReset(ByVal requestedYear As Long)
    Dim msg As String
    msg = CStr(requestedYear) & "년으로 재생성합니다." & vbCrLf & _
          "모든 월의 출퇴근·제외시간·비고·급량 사용내역과 급량 장부의 이월금·신청금액·비고가 초기화됩니다." & vbCrLf & _
          "기존 파일을 별도로 보관하세요. 계속하시겠습니까?"
    If requestedYear <> 2027 Then msg = msg & vbCrLf & "2027년 외에는 주말만 지정됩니다. 공휴일은 직접 지정하세요."
    V33ApplyReset requestedYear, (MsgBox(msg, vbYesNo + vbExclamation + vbDefaultButton2, "기준년도 재생성") = vbYes)
End Sub

Public Sub V33ApplyReset(ByVal requestedYear As Long, ByVal approved As Boolean)
    Dim cfg As Worksheet, led As Worksheet, sh As Worksheet
    Dim m As Long, r As Long, lastRow As Long, dt As Date, key As String
    Dim prior As Boolean, n As Long, errMsg As String, holidays As String
    Set cfg = ThisWorkbook.Worksheets("설정")
    If Not approved Then Exit Sub
    If requestedYear < 1901 Or requestedYear > 9998 Then Err.Raise 5, , "Invalid year"
    prior = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    cfg.Range("B1").Value2 = requestedYear
    cfg.Range("B15").Value2 = requestedYear
    holidays = "|0101|0208|0209|0301|0503|0505|0513|0719|0816|0914|0915|0916|1004|1011|1227|"
    For m = 1 To 12
        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
        Select Case m
            Case 2: lastRow = 30
            Case 4, 6, 9, 11: lastRow = 31
            Case Else: lastRow = 32
        End Select
        sh.Range("C2:D" & lastRow & ",I2:K" & lastRow).ClearContents
        For r = 2 To lastRow
            dt = DateSerial(requestedYear, m, r - 1)
            key = Format(dt, "mmdd")
            If Month(dt) <> m Then
                sh.Cells(r, 2).ClearContents
            ElseIf Weekday(dt, vbMonday) >= 6 Or (requestedYear = 2027 And InStr(1, holidays, "|" & key & "|") > 0) Then
                sh.Cells(r, 2).Value2 = "휴일"
            Else
                sh.Cells(r, 2).Value2 = "평일"
            End If
            sh.Cells(r, 5).Formula = "=IF($B" & r & "=""평일"",TIME(1,0,0),0)"
        Next r
    Next m
    Set led = ThisWorkbook.Worksheets("급량")
    lastRow = led.ListObjects("V33Ledger").Range.Rows.Count
    led.Range("B2:N" & lastRow & ",Q2:Q" & lastRow).ClearContents
    ThisWorkbook.V33CaptureDayTypes
    ThisWorkbook.V33CaptureVendors
    Application.CalculateFullRebuild
    Application.EnableEvents = prior
    Exit Sub
Failed:
    n = Err.Number: errMsg = Err.Description
    Application.EnableEvents = prior
    Err.Raise n, "V33ApplyReset", errMsg
End Sub
