Option Explicit

'==============================================================================
' v3.4 Improvement #4: 인사랑 초과근무목록(.xls/.xlsx) 자동 가져오기 (A안)
' - 원본 파일 읽기전용 열기 후 메모리 배열만 파싱하고 즉시 닫음(개인정보 미잔존)
' - 자료구분 중복 제거: 정산 > 확인 우선, 사전/반려/취소 제외
' - 신청시간 클램핑(기본 ON): MAX(실제출근, 신청출근) ~ MIN(실제퇴근, 신청퇴근)
' - [휴일근무] 자동 구분, 평일 1시간 공제는 v3.4 수식이 자동 적용
' - 기존 추가제외(E)·급량조정(I)·비고(J)·급량사용(K:L)은 절대 덮어쓰거나 지우지 않음
'   (단, E가 비어 있고 인사랑 제외(분)>0인 경우에만 추가제외 자동 채움)
'==============================================================================

Public Sub SetupImportButton()
    Dim ws As Worksheet
    Dim tgt As Range
    Dim btn As Button
    Dim btnName As String

    Set ws = ThisWorkbook.Worksheets("설정")
    Set tgt = ws.Range("C2:C3")
    btnName = "btnImportInsarang"

    On Error Resume Next
    ws.Buttons(btnName).Delete
    On Error GoTo 0

    Set btn = ws.Buttons.Add( _
        Left:=tgt.Left, _
        Top:=tgt.Top + 4, _
        Width:=tgt.Width, _
        Height:=tgt.Height - 4 _
    )
    With btn
        .name = btnName
        .Caption = "인사랑 가져오기"
        .OnAction = "ImportInsarangInteractive"
    End With
End Sub

Public Sub ImportInsarangInteractive()
    Dim filePath As Variant
    Dim data As Variant
    Dim cols As Object
    Dim empList As Variant
    Dim empKey As String
    Dim empIdx As Long
    Dim prompt As String
    Dim ans As String
    Dim i As Long
    Dim minYear As Long, maxYear As Long, genYear As Long
    Dim allowYearMismatch As Boolean
    Dim overwriteMode As String
    Dim hasExisting As Boolean
    Dim resp As VbMsgBoxResult
    Dim summary As String

    On Error GoTo Failed

    filePath = Application.GetOpenFilename( _
        FileFilter:="Excel 파일 (*.xls; *.xlsx; *.xlsm), *.xls; *.xlsx; *.xlsm", _
        Title:="인사랑 초과근무목록 파일 선택" _
    )
    If VarType(filePath) = vbBoolean Then Exit Sub

    If Not V34ReadInsarangData(CStr(filePath), data, cols) Then
        MsgBox "인사랑 초과근무목록 헤더(근무일자·출근(실제)·퇴근(실제))를 찾을 수 없습니다." & vbCrLf & _
               "인사랑에서 내려받은 초과근무목록 파일인지 확인하세요.", vbExclamation, "인사랑 가져오기"
        Exit Sub
    End If

    empList = V34CollectEmployees(data, cols)
    If IsArray(empList) Then
        If UBound(empList, 1) > 1 Then
            prompt = "파일에 여러 명의 기록이 있습니다. 가져올 대상 번호를 입력하세요:" & vbCrLf
            For i = 1 To UBound(empList, 1)
                prompt = prompt & CStr(i) & ". " & empList(i, 2) & vbCrLf
            Next i
            ans = InputBox(prompt, "인사랑 가져오기 - 대상자 선택", "1")
            If Len(Trim$(ans)) = 0 Then Exit Sub
            If Not IsNumeric(ans) Then
                MsgBox "유효한 번호를 입력하세요.", vbExclamation, "인사랑 가져오기"
                Exit Sub
            End If
            empIdx = CLng(ans)
            If empIdx < 1 Or empIdx > UBound(empList, 1) Then
                MsgBox "목록 범위 내 번호를 입력하세요.", vbExclamation, "인사랑 가져오기"
                Exit Sub
            End If
            empKey = CStr(empList(empIdx, 1))
        ElseIf UBound(empList, 1) = 1 Then
            empKey = CStr(empList(1, 1))
        End If
    End If

    V34ScanYearsAndConflict data, cols, empKey, minYear, maxYear, hasExisting
    If minYear = 0 Then
        MsgBox "가져올 유효한 초과근무 기록이 없습니다. (사전·00:00·반려 건 제외)", vbInformation, "인사랑 가져오기"
        Exit Sub
    End If

    genYear = V33GeneratedYearValue()
    allowYearMismatch = False
    If minYear <> genYear Or maxYear <> genYear Then
        resp = MsgBox( _
            "선택한 파일의 근무연도(" & CStr(minYear) & "년)가 현재 통합문서 기준년도(" & CStr(genYear) & "년)와 다릅니다." & vbCrLf & _
            "월·일 기준으로 현재 통합문서에 반영할까요?" & vbCrLf & _
            "(기준년도를 먼저 바꾸려면 '아니오'를 누른 뒤 설정!B1 재생성을 실행하세요.)", _
            vbYesNo + vbQuestion + vbDefaultButton2, "인사랑 가져오기 - 연도 확인")
        If resp <> vbYes Then Exit Sub
        allowYearMismatch = True
    End If

    overwriteMode = "overwrite"
    If hasExisting Then
        resp = MsgBox( _
            "대상 월에 이미 입력된 출퇴근 기록이 있습니다." & vbCrLf & _
            "- 예(Yes): 기존 출퇴근(C·D) 덮어쓰기 (추가제외·급량조정·비고·급량사용 유지)" & vbCrLf & _
            "- 아니오(No): 빈 날짜만 채우기" & vbCrLf & _
            "- 취소(Cancel): 가져오기 중단", _
            vbYesNoCancel + vbQuestion + vbDefaultButton2, "인사랑 가져오기 - 기존 기록 확인")
        If resp = vbCancel Then Exit Sub
        If resp = vbNo Then overwriteMode = "fill"
    End If

    summary = V34ImportInsarangArray(data, cols, empKey, overwriteMode, True, True, allowYearMismatch)
    MsgBox summary, vbInformation, "인사랑 가져오기 완료"
    Exit Sub

Failed:
    MsgBox "인사랑 가져오기 중 오류가 발생했습니다: " & Err.Description, vbCritical, "인사랑 가져오기 오류"
End Sub

Public Function V34ImportInsarangCore( _
    ByVal filePath As String, _
    Optional ByVal employeeKey As String = "", _
    Optional ByVal overwriteMode As String = "overwrite", _
    Optional ByVal clampToRequest As Boolean = True, _
    Optional ByVal syncHolidays As Boolean = True, _
    Optional ByVal allowYearMismatch As Boolean = False _
) As String
    Dim data As Variant
    Dim cols As Object
    Dim empList As Variant

    If Not V34ReadInsarangData(filePath, data, cols) Then
        Err.Raise 5, "V34ImportInsarangCore", "인사랑 초과근무목록 헤더를 찾을 수 없습니다."
    End If
    If Len(employeeKey) = 0 Then
        empList = V34CollectEmployees(data, cols)
        If IsArray(empList) Then
            If UBound(empList, 1) = 1 Then employeeKey = CStr(empList(1, 1))
        End If
    End If
    V34ImportInsarangCore = V34ImportInsarangArray(data, cols, employeeKey, overwriteMode, clampToRequest, syncHolidays, allowYearMismatch)
End Function

Private Function V34ReadInsarangData(ByVal filePath As String, ByRef outData As Variant, ByRef outCols As Object) As Boolean
    Dim srcWb As Workbook
    Dim srcSh As Worksheet
    Dim priorEvents As Boolean
    Dim priorAlerts As Boolean
    Dim priorUpdating As Boolean
    Dim ur As Range
    Dim raw As Variant
    Dim r As Long, c As Long, maxR As Long, maxC As Long
    Dim hdr As String
    Dim foundRow As Long
    Dim colMap As Object

    priorEvents = Application.EnableEvents
    priorAlerts = Application.DisplayAlerts
    priorUpdating = Application.ScreenUpdating
    On Error GoTo Cleanup

    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    Set srcWb = Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True)
    Set srcSh = srcWb.Worksheets(1)
    Set ur = srcSh.UsedRange
    If ur.Rows.Count < 2 Or ur.Columns.Count < 3 Then GoTo Cleanup
    raw = ur.Value2
    srcWb.Close SaveChanges:=False
    Set srcWb = Nothing

    maxR = UBound(raw, 1)
    maxC = UBound(raw, 2)
    Set colMap = CreateObject("Scripting.Dictionary")

    For r = 1 To IIf(maxR < 10, maxR, 10)
        colMap.RemoveAll
        For c = 1 To maxC
            hdr = V34NormHeader(raw(r, c))
            Select Case hdr
                Case "근무일자": colMap("date") = c
                Case "고유식별번호": colMap("empId") = c
                Case "성명": colMap("empName") = c
                Case "현업여부": colMap("field") = c
                Case "휴일구분": colMap("hol") = c
                Case "자료구분": colMap("kind") = c
                Case "결재상태": colMap("appr") = c
                Case "출근(신청)", "신청출근": colMap("reqIn") = c
                Case "퇴근(신청)", "신청퇴근": colMap("reqOut") = c
                Case "출근(실제)", "실제출근": colMap("actIn") = c
                Case "퇴근(실제)", "실제퇴근": colMap("actOut") = c
                Case "제외(분)", "제외시간(분)": colMap("excl") = c
                Case "근무내역": colMap("note") = c
            End Select
        Next c
        If colMap.Exists("date") And colMap.Exists("actIn") And colMap.Exists("actOut") Then
            foundRow = r
            Exit For
        End If
    Next r

    If foundRow > 0 Then
        colMap("headerRow") = foundRow
        outData = raw
        Set outCols = colMap
        V34ReadInsarangData = True
    End If

Cleanup:
    If Not srcWb Is Nothing Then
        On Error Resume Next
        srcWb.Close SaveChanges:=False
        On Error GoTo 0
    End If
    Application.EnableEvents = priorEvents
    Application.DisplayAlerts = priorAlerts
    Application.ScreenUpdating = priorUpdating
End Function

Private Function V34NormHeader(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    s = CStr(v)
    s = Replace(s, " ", "")
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, vbTab, "")
    s = Replace(s, ChrW(160), "")
    V34NormHeader = s
End Function

Private Function V34Str(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    V34Str = Trim$(CStr(v))
End Function

Private Function V34RowEmpKey(ByRef data As Variant, ByVal r As Long, ByVal cols As Object) As String
    Dim idStr As String, nmStr As String
    If cols.Exists("empId") Then idStr = V34Str(data(r, CLng(cols("empId"))))
    If cols.Exists("empName") Then nmStr = V34Str(data(r, CLng(cols("empName"))))
    If Len(idStr) > 0 And Len(nmStr) > 0 Then
        V34RowEmpKey = idStr & "|" & nmStr
    ElseIf Len(nmStr) > 0 Then
        V34RowEmpKey = nmStr
    Else
        V34RowEmpKey = idStr
    End If
End Function

Private Function V34RowEmpLabel(ByRef data As Variant, ByVal r As Long, ByVal cols As Object) As String
    Dim idStr As String, nmStr As String
    If cols.Exists("empId") Then idStr = V34Str(data(r, CLng(cols("empId"))))
    If cols.Exists("empName") Then nmStr = V34Str(data(r, CLng(cols("empName"))))
    If Len(nmStr) > 0 And Len(idStr) > 0 Then
        V34RowEmpLabel = nmStr & " (" & idStr & ")"
    ElseIf Len(nmStr) > 0 Then
        V34RowEmpLabel = nmStr
    Else
        V34RowEmpLabel = idStr
    End If
End Function

Private Function V34CollectEmployees(ByRef data As Variant, ByVal cols As Object) As Variant
    Dim seen As Object
    Dim r As Long, startR As Long, maxR As Long
    Dim dt As Date, k As String, lbl As String
    Dim res() As Variant, keys As Variant, i As Long

    Set seen = CreateObject("Scripting.Dictionary")
    startR = CLng(cols("headerRow")) + 1
    maxR = UBound(data, 1)

    For r = startR To maxR
        If V34ParseDateValue(data(r, CLng(cols("date"))), dt) Then
            k = V34RowEmpKey(data, r, cols)
            If Len(k) > 0 Then
                If Not seen.Exists(k) Then
                    lbl = V34RowEmpLabel(data, r, cols)
                    seen.Add k, lbl
                End If
            End If
        End If
    Next r

    If seen.Count = 0 Then Exit Function
    ReDim res(1 To seen.Count, 1 To 2)
    keys = seen.Keys
    For i = 0 To seen.Count - 1
        res(i + 1, 1) = keys(i)
        res(i + 1, 2) = seen(keys(i))
    Next i
    V34CollectEmployees = res
End Function

Private Sub V34ScanYearsAndConflict( _
    ByRef data As Variant, ByVal cols As Object, ByVal empKey As String, _
    ByRef outMinYear As Long, ByRef outMaxYear As Long, ByRef outHasExisting As Boolean _
)
    Dim r As Long, startR As Long, maxR As Long
    Dim dt As Date, y As Long, m As Long, d As Long
    Dim kindStr As String, apprStr As String
    Dim actIn As Double, actOut As Double
    Dim sh As Worksheet, lastRow As Long, targetRow As Long

    outMinYear = 0: outMaxYear = 0: outHasExisting = False
    startR = CLng(cols("headerRow")) + 1
    maxR = UBound(data, 1)

    For r = startR To maxR
        If Not V34ParseDateValue(data(r, CLng(cols("date"))), dt) Then GoTo NextR
        If Len(empKey) > 0 Then
            If StrComp(V34RowEmpKey(data, r, cols), empKey, vbTextCompare) <> 0 Then GoTo NextR
        End If
        If cols.Exists("kind") Then
            kindStr = V34Str(data(r, CLng(cols("kind"))))
            If kindStr = "사전" Then GoTo NextR
        End If
        If cols.Exists("appr") Then
            apprStr = V34Str(data(r, CLng(cols("appr"))))
            If V34IsRejectedStatus(apprStr) Then GoTo NextR
        End If
        actIn = V34ParseTimeValue(data(r, CLng(cols("actIn"))))
        actOut = V34ParseTimeValue(data(r, CLng(cols("actOut"))))
        If actIn < 0 Or actOut < 0 Or actOut <= actIn Then GoTo NextR

        y = Year(dt): m = month(dt): d = Day(dt)
        If outMinYear = 0 Or y < outMinYear Then outMinYear = y
        If y > outMaxYear Then outMaxYear = y

        If Not outHasExisting Then
            Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
            lastRow = V33FixedLast(m)
            targetRow = d + 1
            If targetRow >= 2 And targetRow <= lastRow Then
                If Not IsEmpty(sh.Cells(targetRow, 3).Value2) Or Not IsEmpty(sh.Cells(targetRow, 4).Value2) Then
                    outHasExisting = True
                End If
            End If
        End If
NextR:
    Next r
End Sub

Private Function V34IsRejectedStatus(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    If InStr(1, s, "반려", vbTextCompare) > 0 _
        Or InStr(1, s, "취소", vbTextCompare) > 0 _
        Or InStr(1, s, "회수", vbTextCompare) > 0 _
        Or InStr(1, s, "삭제", vbTextCompare) > 0 _
        Or InStr(1, s, "미결", vbTextCompare) > 0 Then
        V34IsRejectedStatus = True
    End If
End Function

Private Function V34ParseDateValue(ByVal v As Variant, ByRef outDate As Date) As Boolean
    Dim s As String, parts As Variant
    Dim y As Long, m As Long, d As Long
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsDate(v) And VarType(v) = vbDate Then
        outDate = DateSerial(Year(v), month(v), Day(v))
        V34ParseDateValue = True
        Exit Function
    End If
    If VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbSingle Then
        If CDbl(v) >= 1 And CDbl(v) <= 2958465 Then
            outDate = CDate(Fix(CDbl(v)))
            V34ParseDateValue = True
            Exit Function
        End If
    End If
    s = V34Str(v)
    If Len(s) >= 8 Then
        s = Left$(s, 10)
        s = Replace(s, ".", "-")
        s = Replace(s, "/", "-")
        parts = Split(s, "-")
        If UBound(parts) = 2 Then
            If IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2)) Then
                y = CLng(parts(0)): m = CLng(parts(1)): d = CLng(parts(2))
                If y >= 1901 And y <= 9998 And m >= 1 And m <= 12 And d >= 1 And d <= 31 Then
                    outDate = DateSerial(y, m, d)
                    If Year(outDate) = y And month(outDate) = m And Day(outDate) = d Then
                        V34ParseDateValue = True
                    End If
                End If
            End If
        End If
    End If
End Function

Private Function V34ParseTimeValue(ByVal v As Variant) As Double
    Dim s As String, parts As Variant
    Dim hh As Long, mm As Long, mins As Long
    V34ParseTimeValue = -1
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbSingle Or VarType(v) = vbDate Then
        If CDbl(v) >= 0 And CDbl(v) < 1 Then
            mins = CLng(Round(CDbl(v) * 1440, 0))
            If mins >= 0 And mins < 1440 Then
                V34ParseTimeValue = CDbl(TimeSerial(mins \ 60, mins Mod 60, 0))
            End If
            Exit Function
        End If
    End If
    s = V34Str(v)
    If Len(s) = 0 Then Exit Function
    parts = Split(s, ":")
    If UBound(parts) >= 1 And UBound(parts) <= 2 Then
        If IsNumeric(parts(0)) And IsNumeric(parts(1)) Then
            hh = CLng(parts(0)): mm = CLng(parts(1))
            If hh >= 0 And hh <= 23 And mm >= 0 And mm <= 59 Then
                V34ParseTimeValue = CDbl(TimeSerial(hh, mm, 0))
            End If
        End If
    End If
End Function

Private Function V34ParseMinutes(ByVal v As Variant) As Long
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsNumeric(v) Then
        V34ParseMinutes = CLng(Fix(CDbl(v)))
        If V34ParseMinutes < 0 Then V34ParseMinutes = 0
        Exit Function
    End If
    s = V34Str(v)
    If IsNumeric(s) Then
        V34ParseMinutes = CLng(Fix(CDbl(s)))
        If V34ParseMinutes < 0 Then V34ParseMinutes = 0
    End If
End Function

Private Function V34ImportInsarangArray( _
    ByRef data As Variant, ByVal cols As Object, ByVal empKey As String, _
    ByVal overwriteMode As String, ByVal clampToRequest As Boolean, _
    ByVal syncHolidays As Boolean, ByVal allowYearMismatch As Boolean _
) As String
    Dim records As Object, rec As Variant
    Dim r As Long, startR As Long, maxR As Long
    Dim dt As Date, dateKey As String
    Dim kindStr As String, apprStr As String, holStr As String, noteStr As String, fieldStr As String
    Dim prio As Long, oldPrio As Long
    Dim reqIn As Double, reqOut As Double, actIn As Double, actOut As Double
    Dim exclMin As Long, isHol As Boolean
    Dim skippedPre As Long, skippedRej As Long, skippedZero As Long
    Dim skippedLeap As Long, skippedExisting As Long, skippedClamped As Long
    Dim weekdayCount As Long, holidayCount As Long, exclCount As Long, exclKeptCount As Long, exclKeptDates As String
    Dim clampedCount As Long, clampedDates As String
    Dim afterEndCount As Long, holSyncedCount As Long
    Dim fieldMismatch As Boolean
    Dim genYear As Long, cfg As Worksheet, holidayDutyOn As Boolean, endLimit As Double, cfgField As Boolean
    Dim monthsTouched As Object, mKey As Variant, m As Long
    Dim snapshots(1 To 12) As Variant, endRows(1 To 12) As Long, sh As Worksheet
    Dim priorEvents As Boolean, oldCalc As XlCalculation, priorUpdating As Boolean
    Dim prepared As Boolean
    Dim key As Variant, targetRow As Long, finalIn As Double, finalOut As Double
    Dim curHol As String, newHol As String
    Dim monthNames As String, summary As String
    Dim errNum As Long, errDesc As String

    Set cfg = ThisWorkbook.Worksheets("설정")
    genYear = V33GeneratedYearValue()
    holidayDutyOn = (V34Str(cfg.Range("B6").Value2) = "예")
    cfgField = (V34Str(cfg.Range("B12").Value2) = "예")
    If IsNumeric(cfg.Range("B5").Value2) Then endLimit = CDbl(cfg.Range("B5").Value2) Else endLimit = CDbl(TimeSerial(20, 0, 0))

    Set records = CreateObject("Scripting.Dictionary")
    startR = CLng(cols("headerRow")) + 1
    maxR = UBound(data, 1)

    For r = startR To maxR
        If Not V34ParseDateValue(data(r, CLng(cols("date"))), dt) Then GoTo NextRow
        If Len(empKey) > 0 Then
            If StrComp(V34RowEmpKey(data, r, cols), empKey, vbTextCompare) <> 0 Then GoTo NextRow
        End If

        kindStr = ""
        If cols.Exists("kind") Then kindStr = V34Str(data(r, CLng(cols("kind"))))
        If kindStr = "사전" Then
            skippedPre = skippedPre + 1
            GoTo NextRow
        End If

        If cols.Exists("appr") Then
            apprStr = V34Str(data(r, CLng(cols("appr"))))
            If V34IsRejectedStatus(apprStr) Then
                skippedRej = skippedRej + 1
                GoTo NextRow
            End If
        End If

        actIn = V34ParseTimeValue(data(r, CLng(cols("actIn"))))
        actOut = V34ParseTimeValue(data(r, CLng(cols("actOut"))))
        If actIn < 0 Or actOut < 0 Or actOut <= actIn Then
            skippedZero = skippedZero + 1
            GoTo NextRow
        End If

        If Year(dt) <> genYear And Not allowYearMismatch Then
            Err.Raise 5, "V34ImportInsarangCore", "파일 연도(" & CStr(Year(dt)) & ")가 기준년도(" & CStr(genYear) & ")와 다릅니다."
        End If

        If kindStr = "정산" Then
            prio = 3
        ElseIf kindStr = "확인" Then
            prio = 2
        Else
            prio = 1
        End If

        reqIn = -1: reqOut = -1
        If cols.Exists("reqIn") Then reqIn = V34ParseTimeValue(data(r, CLng(cols("reqIn"))))
        If cols.Exists("reqOut") Then reqOut = V34ParseTimeValue(data(r, CLng(cols("reqOut"))))

        exclMin = 0
        If cols.Exists("excl") Then exclMin = V34ParseMinutes(data(r, CLng(cols("excl"))))

        holStr = ""
        If cols.Exists("hol") Then holStr = V34Str(data(r, CLng(cols("hol"))))
        noteStr = ""
        If cols.Exists("note") Then noteStr = V34Str(data(r, CLng(cols("note"))))
        isHol = (holStr = "휴일") Or (InStr(1, noteStr, "[휴일근무]", vbTextCompare) > 0)

        If cols.Exists("field") Then
            fieldStr = V34Str(data(r, CLng(cols("field"))))
            If (fieldStr = "현업" And Not cfgField) Or (fieldStr = "비현업" And cfgField) Then
                fieldMismatch = True
            End If
        End If

        dateKey = Format$(dt, "yyyy-mm-dd")
        If records.Exists(dateKey) Then
            rec = records(dateKey)
            oldPrio = CLng(rec(0))
            If prio < oldPrio Then GoTo NextRow
        End If
        ' rec: (0=prio, 1=month, 2=day, 3=isHol, 4=actIn, 5=actOut, 6=reqIn, 7=reqOut, 8=exclMin)
        records(dateKey) = Array(prio, month(dt), Day(dt), isHol, actIn, actOut, reqIn, reqOut, exclMin)
NextRow:
    Next r

    If records.Count = 0 Then
        V34ImportInsarangArray = "가져올 유효한 기록이 없습니다. (사전 " & CStr(skippedPre) & "건 제외)"
        Exit Function
    End If

    ' Identify touched months and verify protection
    Set monthsTouched = CreateObject("Scripting.Dictionary")
    For Each key In records.Keys
        rec = records(key)
        m = CLng(rec(1))
        If Not monthsTouched.Exists(m) Then monthsTouched.Add m, True
    Next key

    For Each mKey In monthsTouched.Keys
        m = CLng(mKey)
        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
        If sh.ProtectContents Then Err.Raise 5, "V34ImportInsarangCore", sh.name & " 시트가 보호되어 있습니다."
        endRows(m) = V33FixedLast(m)
        snapshots(m) = V33TypedSnapshot(sh.Range("A1:N" & (endRows(m) + 4)))
    Next mKey
    prepared = True

    priorEvents = Application.EnableEvents
    oldCalc = Application.Calculation
    priorUpdating = Application.ScreenUpdating
    On Error GoTo Failed

    ThisWorkbook.V33FlushPending True
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False

    For Each key In records.Keys
        rec = records(key)
        m = CLng(rec(1))
        targetRow = CLng(rec(2)) + 1
        isHol = CBool(rec(3))
        actIn = CDbl(rec(4))
        actOut = CDbl(rec(5))
        reqIn = CDbl(rec(6))
        reqOut = CDbl(rec(7))
        exclMin = CLng(rec(8))

        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
        If targetRow < 2 Or targetRow > endRows(m) Then
            skippedLeap = skippedLeap + 1
            GoTo NextRec
        End If
        If IsEmpty(sh.Cells(targetRow, 1).Value2) Then
            skippedLeap = skippedLeap + 1
            GoTo NextRec
        End If

        If LCase$(overwriteMode) = "fill" Then
            If Not IsEmpty(sh.Cells(targetRow, 3).Value2) Or Not IsEmpty(sh.Cells(targetRow, 4).Value2) Then
                skippedExisting = skippedExisting + 1
                GoTo NextRec
            End If
        End If

        finalIn = actIn
        finalOut = actOut
        If clampToRequest And Not (isHol And holidayDutyOn) And reqIn >= 0 And reqOut >= 0 And reqOut > reqIn Then
            If reqIn > finalIn Then finalIn = reqIn
            If reqOut < finalOut Then finalOut = reqOut
            If finalOut <= finalIn Then
                skippedClamped = skippedClamped + 1
                GoTo NextRec
            End If
            If Abs(finalIn - actIn) > 0.0000001 Or Abs(finalOut - actOut) > 0.0000001 Then
                clampedCount = clampedCount + 1
                If clampedCount <= 5 Then
                    If Len(clampedDates) > 0 Then clampedDates = clampedDates & ", "
                    clampedDates = clampedDates & CStr(m) & "/" & CStr(CLng(rec(2)))
                End If
            End If
        End If

        If syncHolidays Then
            curHol = V34Str(sh.Cells(targetRow, 2).Value2)
            newHol = IIf(isHol, "휴일", "평일")
            If curHol <> newHol Then
                sh.Cells(targetRow, 2).Value2 = newHol
                holSyncedCount = holSyncedCount + 1
            End If
        End If

        sh.Cells(targetRow, 3).Value2 = finalIn
        sh.Cells(targetRow, 4).Value2 = finalOut
        ' Preserve existing E(추가제외) & I(급량조정) & J(비고) & K:L(급량사용/금액).
        ' Only fill E when it is currently blank and Insarang has 제외(분) > 0.
        If exclMin > 0 And exclMin < 1440 Then
            If IsEmpty(sh.Cells(targetRow, 5).Value2) Then
                sh.Cells(targetRow, 5).Value2 = CDbl(TimeSerial(exclMin \ 60, exclMin Mod 60, 0))
                exclCount = exclCount + 1
            Else
                If Abs(CDbl(sh.Cells(targetRow, 5).Value2) - CDbl(TimeSerial(exclMin \ 60, exclMin Mod 60, 0))) > 0.0000001 Then
                    exclKeptCount = exclKeptCount + 1
                    If exclKeptCount <= 5 Then
                        If Len(exclKeptDates) > 0 Then exclKeptDates = exclKeptDates & ", "
                        exclKeptDates = exclKeptDates & CStr(m) & "/" & CStr(CLng(rec(2)))
                    End If
                End If
            End If
        End If

        If isHol Then
            holidayCount = holidayCount + 1
        Else
            weekdayCount = weekdayCount + 1
            If finalOut > endLimit + 0.0000001 Then afterEndCount = afterEndCount + 1
        End If
NextRec:
    Next key

    Application.Calculation = oldCalc
    Application.Calculate
    ThisWorkbook.V33CaptureMonths
    Application.EnableEvents = priorEvents
    Application.ScreenUpdating = priorUpdating

    For m = 1 To 12
        If monthsTouched.Exists(m) Then
            If Len(monthNames) > 0 Then monthNames = monthNames & ", "
            monthNames = monthNames & CStr(m) & "월"
        End If
    Next m

    summary = "[" & monthNames & "] 인사랑 가져오기 완료" & vbCrLf & _
              "- 평일 반영: " & CStr(weekdayCount) & "건" & vbCrLf & _
              "- 휴일 반영: " & CStr(holidayCount) & "건" & IIf(holidayDutyOn, " (휴일근무수당 예 → 휴근 집계)", "")
    If clampedCount > 0 Then
        summary = summary & vbCrLf & "- 신청시간 범위 보정(클램핑): " & CStr(clampedCount) & "건 (" & clampedDates & IIf(clampedCount > 5, " 외", "") & ")"
    End If
    If exclCount > 0 Then
        summary = summary & vbCrLf & "- 추가제외 채움(빈 칸): " & CStr(exclCount) & "건 (평일 기본 1시간은 수식 자동 공제)"
    End If
    If exclKeptCount > 0 Then
        summary = summary & vbCrLf & "- 참고: 기존 추가제외(E열) 유지 " & CStr(exclKeptCount) & "건 (" & exclKeptDates & IIf(exclKeptCount > 5, " 외", "") & " - 인사랑 제외분과 다름)"
    End If
    If holSyncedCount > 0 Then
        summary = summary & vbCrLf & "- 휴일구분 동기화: " & CStr(holSyncedCount) & "건"
    End If
    If afterEndCount > 0 Then
        summary = summary & vbCrLf & "- 참고: 설정 종료시각(" & Format$(endLimit, "hh:mm") & ") 이후 퇴근 " & CStr(afterEndCount) & "건"
    End If
    If skippedPre > 0 Or skippedRej > 0 Or skippedExisting > 0 Or skippedClamped > 0 Or skippedLeap > 0 Then
        summary = summary & vbCrLf & "- 제외/건너뜀: 사전 " & CStr(skippedPre) & "건"
        If skippedRej > 0 Then summary = summary & ", 반려/취소 " & CStr(skippedRej) & "건"
        If skippedExisting > 0 Then summary = summary & ", 기존기록 유지 " & CStr(skippedExisting) & "건"
        If skippedClamped > 0 Then summary = summary & ", 신청범위 외 " & CStr(skippedClamped) & "건"
        If skippedLeap > 0 Then summary = summary & ", 윤년/날짜불일치 " & CStr(skippedLeap) & "건"
    End If
    summary = summary & vbCrLf & "- 기존 추가제외(E)·급량조정(I)·비고(J)·급량사용(K:L)은 유지했습니다."
    If fieldMismatch Then
        summary = summary & vbCrLf & "※ 안내: 파일의 현업여부가 현재 설정!B12와 다릅니다. 설정 시트를 확인하세요."
    End If

    V34ImportInsarangArray = summary
    Exit Function

Failed:
    errNum = Err.Number: errDesc = Err.Description
    If prepared Then
        On Error Resume Next
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
        For Each mKey In monthsTouched.Keys
            m = CLng(mKey)
            ThisWorkbook.Worksheets(CStr(m) & "월").Range("A1:N" & (endRows(m) + 4)).Formula2 = snapshots(m)
        Next mKey
        Application.Calculation = oldCalc
        Application.Calculate
        ThisWorkbook.V33CaptureMonths
        On Error GoTo 0
    End If
    Application.Calculation = oldCalc
    Application.EnableEvents = priorEvents
    Application.ScreenUpdating = priorUpdating
    Err.Raise errNum, "V34ImportInsarangCore", errDesc
End Function
