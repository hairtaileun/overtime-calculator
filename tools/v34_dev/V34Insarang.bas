Option Explicit

'==============================================================================
' v3.4 Improvement #4: 인사랑 초과근무목록(.xls/.xlsx) 자동 가져오기 (A안)
' - 원본 파일 읽기전용 열기 후 메모리 배열만 파싱하고 즉시 닫음(개인정보 미잔존)
' - 자료구분/결재상태 허용:
'   * 사전 제외
'   * 확인: 결재진행·결재완료(결제진행·결제완료·승인·완료·처리)만 허용
'   * 정산: 처리·결재완료 등 확정 건 우선(정산 > 확인)
'   * 반려·취소·회수·미상신·작성중·미결 등은 제외
' - 신청시간 클램핑(기본 ON): MAX(실제출근, 신청출근) ~ MIN(실제퇴근, 신청퇴근)
' - 제외(분) 환산: 평일 비현업(B12=아니오)은 MAX(0, 제외-60), 현업·휴일은 그대로
' - 덮어쓰기 전 스크롤 미리보기(V34ImportPreviewForm)로 변경건 전체 1:1 확인 후 반영
' - 반영 열: B(휴일여부), C(출근), D(퇴근), E(추가제외 환산분)
' - 유지 열: I(급량조정), J(비고), K:L(급량사용·사용금액)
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

Public Sub SetupConservativeCheckBox()
    Dim ws As Worksheet
    Dim tgt As Range
    Dim cb As CheckBox
    Dim cbName As String
    Dim curVal As Boolean

    Set ws = ThisWorkbook.Worksheets("설정")
    Set tgt = ws.Range("B15")
    cbName = "chkConservative"

    If VarType(tgt.Value2) = vbBoolean Then
        curVal = CBool(tgt.Value2)
    Else
        curVal = True
        tgt.Value2 = True
    End If
    tgt.NumberFormat = ";;;"

    On Error Resume Next
    ws.CheckBoxes(cbName).Delete
    On Error GoTo 0

    Set cb = ws.CheckBoxes.Add( _
        Left:=tgt.Left + 8, _
        Top:=tgt.Top + 2, _
        Width:=tgt.Width - 14, _
        Height:=tgt.Height - 4 _
    )
    With cb
        .name = cbName
        .Caption = "적용 (±1분)"
        .LinkedCell = "$B$15"
        .Value = IIf(curVal, xlOn, xlOff)
        .Placement = xlMoveAndSize
        .OnAction = "V34OnConservativeToggle"
    End With
End Sub

Public Sub V34OnConservativeToggle()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("설정")
    ws.Range("B15").NumberFormat = ";;;"
    ThisWorkbook.V34SyncConservativeState
    On Error GoTo 0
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
    Dim hasExisting As Boolean
    Dim resp As VbMsgBoxResult
    Dim previewText As String
    Dim dlg As V34ImportPreviewForm
    Dim choice As String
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
        MsgBox "가져올 유효한 초과근무 기록이 없습니다." & vbCrLf & _
               "(자료구분이 확인·정산이고 결재진행·결재완료·처리 상태인 기록만 대상입니다.)", vbInformation, "인사랑 가져오기"
        Exit Sub
    End If

    genYear = V33GeneratedYearValue()
    allowYearMismatch = False
    If minYear <> genYear Or maxYear <> genYear Then
        Dim yearLabel As String
        If minYear = maxYear Then
            yearLabel = CStr(minYear) & "년"
        Else
            yearLabel = CStr(minYear) & "~" & CStr(maxYear) & "년"
        End If
        resp = MsgBox( _
            "선택한 파일의 근무연도(" & yearLabel & ")가 현재 통합문서 기준년도(" & CStr(genYear) & "년)와 다릅니다." & vbCrLf & _
            "월·일 기준으로 현재 통합문서에 반영할까요?" & vbCrLf & _
            "(기준년도를 먼저 바꾸려면 '아니오'를 누른 뒤 설정!B1 재생성을 실행하세요.)", _
            vbYesNo + vbQuestion + vbDefaultButton2, "인사랑 가져오기 - 연도 확인")
        If resp <> vbYes Then Exit Sub
        allowYearMismatch = True
    End If

    previewText = V34BuildPreviewFromArray(data, cols, empKey, True, True, allowYearMismatch, hasExisting)
    Set dlg = New V34ImportPreviewForm
    dlg.txtPreview.Text = previewText
    dlg.txtPreview.SelStart = 0
    dlg.btnFillOnly.Enabled = hasExisting
    If Not hasExisting Then dlg.btnOverwrite.Caption = "확인 (반영)"
    dlg.Show vbModal
    choice = dlg.UserChoice
    Unload dlg
    Set dlg = Nothing

    If choice <> "overwrite" And choice <> "fill" Then Exit Sub

    summary = V34ImportInsarangArray(data, cols, empKey, choice, True, True, allowYearMismatch)
    MsgBox summary, vbInformation, "인사랑 가져오기 완료"
    Exit Sub

Failed:
    MsgBox "인사랑 가져오기 중 오류가 발생했습니다: " & Err.Description, vbCritical, "인사랑 가져오기 오류"
End Sub

Public Function V34SelfTestPreviewForm() As Boolean
    Dim dlg As V34ImportPreviewForm
    Set dlg = New V34ImportPreviewForm
    Load dlg
    dlg.txtPreview.Text = "미리보기 로드 테스트"
    V34SelfTestPreviewForm = (dlg.UserChoice = "cancel" And dlg.txtPreview.Text = "미리보기 로드 테스트" And dlg.txtPreview.ScrollBars = 2)
    Unload dlg
    Set dlg = Nothing
End Function

Public Function V34PreviewInsarangCore( _
    ByVal filePath As String, _
    Optional ByVal employeeKey As String = "", _
    Optional ByVal clampToRequest As Boolean = True, _
    Optional ByVal syncHolidays As Boolean = True, _
    Optional ByVal allowYearMismatch As Boolean = False _
) As String
    Dim data As Variant
    Dim cols As Object
    Dim empList As Variant
    Dim hasExisting As Boolean

    If Not V34ReadInsarangData(filePath, data, cols) Then
        Err.Raise 5, "V34PreviewInsarangCore", "인사랑 초과근무목록 헤더를 찾을 수 없습니다."
    End If
    If Len(employeeKey) = 0 Then
        empList = V34CollectEmployees(data, cols)
        If IsArray(empList) Then
            If UBound(empList, 1) = 1 Then employeeKey = CStr(empList(1, 1))
        End If
    End If
    V34PreviewInsarangCore = V34BuildPreviewFromArray(data, cols, employeeKey, clampToRequest, syncHolidays, allowYearMismatch, hasExisting)
End Function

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
    Dim openWb As Workbook
    Dim openedByUs As Boolean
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

    For Each openWb In Application.Workbooks
        If StrComp(openWb.FullName, filePath, vbTextCompare) = 0 Then
            Set srcWb = openWb
            Exit For
        End If
    Next openWb
    If srcWb Is Nothing Then
        Set srcWb = Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True)
        openedByUs = True
    End If
    Set srcSh = srcWb.Worksheets(1)
    Set ur = srcSh.UsedRange
    If ur.Rows.Count < 2 Or ur.Columns.Count < 3 Then GoTo Cleanup
    raw = ur.Value2
    If openedByUs Then
        srcWb.Close SaveChanges:=False
        openedByUs = False
    End If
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
                Case "근무형태": colMap("workType") = c
                Case "현업여부": colMap("field") = c
                Case "휴일구분": colMap("hol") = c
                Case "자료구분": colMap("kind") = c
                Case "결재상태", "결제상태": colMap("appr") = c
                Case "출근(기본)", "기본출근": colMap("baseIn") = c
                Case "퇴근(기본)", "기본퇴근": colMap("baseOut") = c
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
    If openedByUs And Not srcWb Is Nothing Then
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

Private Function V34IsAllowedRowStatus(ByVal hasKindCol As Boolean, ByVal kindStr As String, ByVal hasApprCol As Boolean, ByVal apprStr As String) As Boolean
    Dim k As String, a As String
    k = Replace(kindStr, " ", "")
    a = Replace(apprStr, " ", "")

    ' 1. 자료구분 확인: 사전 제외; 자료구분 열이 있으면 확인/정산만 허용
    If k = "사전" Then Exit Function
    If hasKindCol And Len(k) > 0 Then
        If k <> "확인" And k <> "정산" Then Exit Function
    End If

    ' 2. 결재상태 확인: 반려/취소/미상신/작성/미결 제외 후, 확인/결재진행/결재완료/처리만 허용
    If Not hasApprCol Then
        V34IsAllowedRowStatus = True
        Exit Function
    End If
    If InStr(1, a, "반려", vbTextCompare) > 0 _
        Or InStr(1, a, "취소", vbTextCompare) > 0 _
        Or InStr(1, a, "회수", vbTextCompare) > 0 _
        Or InStr(1, a, "삭제", vbTextCompare) > 0 _
        Or InStr(1, a, "미결", vbTextCompare) > 0 _
        Or InStr(1, a, "미완료", vbTextCompare) > 0 _
        Or InStr(1, a, "미상신", vbTextCompare) > 0 _
        Or InStr(1, a, "작성", vbTextCompare) > 0 _
        Or InStr(1, a, "임시", vbTextCompare) > 0 Then
        Exit Function
    End If

    If k = "정산" Then
        If a = "처리" Or InStr(1, a, "완료", vbTextCompare) > 0 Or InStr(1, a, "승인", vbTextCompare) > 0 _
            Or InStr(1, a, "진행", vbTextCompare) > 0 Or InStr(1, a, "확인", vbTextCompare) > 0 Or Len(a) = 0 Then
            V34IsAllowedRowStatus = True
        End If
    Else
        If InStr(1, a, "결재진행", vbTextCompare) > 0 _
            Or InStr(1, a, "결제진행", vbTextCompare) > 0 _
            Or InStr(1, a, "결재중", vbTextCompare) > 0 _
            Or InStr(1, a, "결제중", vbTextCompare) > 0 _
            Or InStr(1, a, "진행", vbTextCompare) > 0 _
            Or InStr(1, a, "결재완료", vbTextCompare) > 0 _
            Or InStr(1, a, "결제완료", vbTextCompare) > 0 _
            Or InStr(1, a, "완료", vbTextCompare) > 0 _
            Or InStr(1, a, "승인", vbTextCompare) > 0 _
            Or InStr(1, a, "확인", vbTextCompare) > 0 _
            Or a = "처리" Then
            V34IsAllowedRowStatus = True
        End If
    End If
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
    Dim hasKind As Boolean, hasAppr As Boolean

    outMinYear = 0: outMaxYear = 0: outHasExisting = False
    startR = CLng(cols("headerRow")) + 1
    maxR = UBound(data, 1)
    hasKind = cols.Exists("kind")
    hasAppr = cols.Exists("appr")

    For r = startR To maxR
        If Not V34ParseDateValue(data(r, CLng(cols("date"))), dt) Then GoTo NextR
        If Len(empKey) > 0 Then
            If StrComp(V34RowEmpKey(data, r, cols), empKey, vbTextCompare) <> 0 Then GoTo NextR
        End If
        kindStr = "": If hasKind Then kindStr = V34Str(data(r, CLng(cols("kind"))))
        apprStr = "": If hasAppr Then apprStr = V34Str(data(r, CLng(cols("appr"))))
        If Not V34IsAllowedRowStatus(hasKind, kindStr, hasAppr, apprStr) Then GoTo NextR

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

Private Function V34ConvertExtraExclMin(ByVal rawExclMin As Long, ByVal isHol As Boolean, ByVal cfgField As Boolean) As Long
    ' 비현업 평일: 인사랑 제외(분)에 기본 60분 공제가 포함되어 있으므로 60분 차감
    ' 현업 평일 및 모든 휴일: 기본 60분 공제 미포함이므로 그대로 사용
    If Not isHol And Not cfgField Then
        If rawExclMin > 60 Then V34ConvertExtraExclMin = rawExclMin - 60 Else V34ConvertExtraExclMin = 0
    Else
        If rawExclMin > 0 Then V34ConvertExtraExclMin = rawExclMin Else V34ConvertExtraExclMin = 0
    End If
End Function

Private Function V34ApplyClamping( _
    ByVal actIn As Double, ByVal actOut As Double, _
    ByVal reqIn As Double, ByVal reqOut As Double, _
    ByVal isHol As Boolean, ByVal holidayDutyOn As Boolean, _
    ByVal clampToRequest As Boolean, _
    ByRef outIn As Double, ByRef outOut As Double, ByRef outClamped As Boolean _
) As Boolean
    Dim effReqIn As Double, effReqOut As Double
    Dim t0900 As Double, t1800 As Double
    outIn = actIn: outOut = actOut: outClamped = False
    If clampToRequest And Not (isHol And holidayDutyOn) And reqIn >= 0 And reqOut >= 0 And reqOut > reqIn Then
        effReqIn = reqIn
        effReqOut = reqOut
        ' 평일은 정규근무(09:00~18:00)를 침범하지 않도록 오전/오후만 신청 건 보호
        If Not isHol Then
            t0900 = CDbl(TimeSerial(9, 0, 0))
            t1800 = CDbl(TimeSerial(18, 0, 0))
            If actIn <= t0900 + 0.0000001 And effReqIn > t0900 Then effReqIn = t0900
            If actOut >= t1800 - 0.0000001 And effReqOut < t1800 Then effReqOut = t1800
        End If
        If effReqIn > outIn Then outIn = effReqIn
        If effReqOut < outOut Then outOut = effReqOut
        If outOut <= outIn Then Exit Function
        If Abs(outIn - actIn) > 0.0000001 Or Abs(outOut - actOut) > 0.0000001 Then outClamped = True
    End If
    V34ApplyClamping = True
End Function

Private Function V34FmtTimeOrBlank(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then
        V34FmtTimeOrBlank = "--:--"
    ElseIf IsNumeric(v) Then
        V34FmtTimeOrBlank = Format$(CDbl(v), "hh:mm")
    Else
        V34FmtTimeOrBlank = CStr(v)
    End If
End Function

Private Function V34FmtExclOrNone(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then
        V34FmtExclOrNone = "없음"
    ElseIf IsNumeric(v) Then
        If CDbl(v) <= 0.0000001 Then
            V34FmtExclOrNone = "없음"
        Else
            V34FmtExclOrNone = Format$(CDbl(v), "hh:mm")
        End If
    Else
        V34FmtExclOrNone = CStr(v)
    End If
End Function

Private Function V34TimeDiffers(ByVal curVal As Variant, ByVal newVal As Double) As Boolean
    If IsEmpty(curVal) Or IsNull(curVal) Or IsError(curVal) Then
        V34TimeDiffers = True
    ElseIf Not IsNumeric(curVal) Then
        V34TimeDiffers = True
    Else
        V34TimeDiffers = (Abs(CDbl(curVal) - newVal) > 0.0000001)
    End If
End Function

Private Function V34ExclDiffers(ByVal curVal As Variant, ByVal newMin As Long) As Boolean
    Dim curMin As Long
    If IsEmpty(curVal) Or IsNull(curVal) Or IsError(curVal) Then
        curMin = 0
    ElseIf IsNumeric(curVal) Then
        curMin = CLng(Round(CDbl(curVal) * 1440, 0))
    Else
        V34ExclDiffers = True
        Exit Function
    End If
    V34ExclDiffers = (curMin <> newMin)
End Function

Private Sub V34SortStringArray(ByRef arr() As String)
    Dim i As Long, j As Long, tmp As String
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If StrComp(arr(j), arr(i), vbBinaryCompare) < 0 Then
                tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            End If
        Next j
    Next i
End Sub

Private Function V34IsNonStdShift(ByVal workTypeStr As String, ByVal baseIn As Double, ByVal baseOut As Double) As Boolean
    Dim wt As String
    wt = Replace(workTypeStr, " ", "")
    If Len(wt) > 0 Then
        If InStr(1, wt, "시차", vbTextCompare) > 0 _
            Or InStr(1, wt, "유연", vbTextCompare) > 0 _
            Or InStr(1, wt, "탄력", vbTextCompare) > 0 _
            Or InStr(1, wt, "선택", vbTextCompare) > 0 _
            Or InStr(1, wt, "단축", vbTextCompare) > 0 _
            Or InStr(1, wt, "육아", vbTextCompare) > 0 _
            Or InStr(1, wt, "모성", vbTextCompare) > 0 Then
            V34IsNonStdShift = True
            Exit Function
        End If
    End If
    If baseIn >= 0 Then
        If CLng(Round(baseIn * 1440, 0)) <> 540 Then
            V34IsNonStdShift = True
            Exit Function
        End If
    End If
    If baseOut >= 0 Then
        If CLng(Round(baseOut * 1440, 0)) <> 1080 Then
            V34IsNonStdShift = True
            Exit Function
        End If
    End If
End Function

Private Sub V34CollectRecords( _
    ByRef data As Variant, ByVal cols As Object, ByVal empKey As String, _
    ByVal allowYearMismatch As Boolean, ByVal cfgField As Boolean, _
    ByRef outRecords As Object, ByRef outMinDate As Date, ByRef outMaxDate As Date, _
    ByRef outSkippedPre As Long, ByRef outSkippedStatus As Long, ByRef outSkippedZero As Long, _
    ByRef outFieldMismatch As Boolean, ByRef outNonStdCount As Long, ByRef outNonStdDates As String _
)
    Dim r As Long, startR As Long, maxR As Long
    Dim dt As Date, dateKey As String
    Dim kindStr As String, apprStr As String, holStr As String, noteStr As String, fieldStr As String, workTypeStr As String
    Dim hasKind As Boolean, hasAppr As Boolean
    Dim prio As Long, oldPrio As Long
    Dim reqIn As Double, reqOut As Double, actIn As Double, actOut As Double, baseIn As Double, baseOut As Double
    Dim rawExclMin As Long, extraExclMin As Long, isHol As Boolean, nonStd As Boolean
    Dim rec As Variant, genYear As Long, seenNonStd As Object

    genYear = V33GeneratedYearValue()
    Set outRecords = CreateObject("Scripting.Dictionary")
    Set seenNonStd = CreateObject("Scripting.Dictionary")
    outMinDate = 0: outMaxDate = 0
    outSkippedPre = 0: outSkippedStatus = 0: outSkippedZero = 0
    outFieldMismatch = False
    outNonStdCount = 0: outNonStdDates = ""

    startR = CLng(cols("headerRow")) + 1
    maxR = UBound(data, 1)
    hasKind = cols.Exists("kind")
    hasAppr = cols.Exists("appr")

    For r = startR To maxR
        If Not V34ParseDateValue(data(r, CLng(cols("date"))), dt) Then GoTo NextRow
        If Len(empKey) > 0 Then
            If StrComp(V34RowEmpKey(data, r, cols), empKey, vbTextCompare) <> 0 Then GoTo NextRow
        End If

        kindStr = "": If hasKind Then kindStr = V34Str(data(r, CLng(cols("kind"))))
        If kindStr = "사전" Then
            outSkippedPre = outSkippedPre + 1
            GoTo NextRow
        End If

        apprStr = "": If hasAppr Then apprStr = V34Str(data(r, CLng(cols("appr"))))
        If Not V34IsAllowedRowStatus(hasKind, kindStr, hasAppr, apprStr) Then
            outSkippedStatus = outSkippedStatus + 1
            GoTo NextRow
        End If

        actIn = V34ParseTimeValue(data(r, CLng(cols("actIn"))))
        actOut = V34ParseTimeValue(data(r, CLng(cols("actOut"))))
        If actIn < 0 Or actOut < 0 Or actOut <= actIn Then
            outSkippedZero = outSkippedZero + 1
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

        rawExclMin = 0
        If cols.Exists("excl") Then rawExclMin = V34ParseMinutes(data(r, CLng(cols("excl"))))

        holStr = "": If cols.Exists("hol") Then holStr = V34Str(data(r, CLng(cols("hol"))))
        noteStr = "": If cols.Exists("note") Then noteStr = V34Str(data(r, CLng(cols("note"))))
        isHol = (holStr = "휴일") Or (InStr(1, noteStr, "[휴일근무]", vbTextCompare) > 0)

        workTypeStr = "": If cols.Exists("workType") Then workTypeStr = V34Str(data(r, CLng(cols("workType"))))
        baseIn = -1: If cols.Exists("baseIn") Then baseIn = V34ParseTimeValue(data(r, CLng(cols("baseIn"))))
        baseOut = -1: If cols.Exists("baseOut") Then baseOut = V34ParseTimeValue(data(r, CLng(cols("baseOut"))))
        nonStd = (Not isHol) And V34IsNonStdShift(workTypeStr, baseIn, baseOut)

        extraExclMin = V34ConvertExtraExclMin(rawExclMin, isHol, cfgField)

        If cols.Exists("field") Then
            fieldStr = V34Str(data(r, CLng(cols("field"))))
            If (fieldStr = "현업" And Not cfgField) Or (fieldStr = "비현업" And cfgField) Then
                outFieldMismatch = True
            End If
        End If

        If outMinDate = 0 Or dt < outMinDate Then outMinDate = dt
        If dt > outMaxDate Then outMaxDate = dt

        dateKey = Format$(dt, "yyyy-mm-dd")
        If outRecords.Exists(dateKey) Then
            rec = outRecords(dateKey)
            oldPrio = CLng(rec(0))
            If prio < oldPrio Then GoTo NextRow
        End If
        If nonStd And Not seenNonStd.Exists(dateKey) Then
            seenNonStd.Add dateKey, True
            outNonStdCount = outNonStdCount + 1
            If outNonStdCount <= 5 Then
                If Len(outNonStdDates) > 0 Then outNonStdDates = outNonStdDates & ", "
                outNonStdDates = outNonStdDates & CStr(month(dt)) & "/" & Format$(Day(dt), "00")
            End If
        End If
        ' rec: (0=prio, 1=month, 2=day, 3=isHol, 4=actIn, 5=actOut, 6=reqIn, 7=reqOut, 8=extraExclMin, 9=dt)
        outRecords(dateKey) = Array(prio, month(dt), Day(dt), isHol, actIn, actOut, reqIn, reqOut, extraExclMin, dt)
NextRow:
    Next r
End Sub

Private Function V34FindMissingInRange(ByVal records As Object, ByVal minDt As Date, ByVal maxDt As Date, ByVal genYear As Long) As String
    Dim curDt As Date, k As String
    Dim m As Long, d As Long, sh As Worksheet, lastRow As Long, r As Long
    Dim cnt As Long, listStr As String

    If minDt = 0 Or maxDt = 0 Then Exit Function
    curDt = minDt
    Do While curDt <= maxDt
        k = Format$(curDt, "yyyy-mm-dd")
        If Not records.Exists(k) Then
            m = month(curDt): d = Day(curDt)
            Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
            lastRow = V33FixedLast(m)
            r = d + 1
            If r >= 2 And r <= lastRow Then
                If Not IsEmpty(sh.Cells(r, 1).Value2) Then
                    If Not IsEmpty(sh.Cells(r, 3).Value2) Or Not IsEmpty(sh.Cells(r, 4).Value2) Then
                        cnt = cnt + 1
                        If Len(listStr) > 0 Then listStr = listStr & ", "
                        listStr = listStr & CStr(m) & "/" & CStr(d)
                    End If
                End If
            End If
        End If
        curDt = DateAdd("d", 1, curDt)
    Loop
    If cnt > 0 Then V34FindMissingInRange = CStr(cnt) & "건 (" & listStr & ")"
End Function

Private Function V34BuildPreviewFromArray( _
    ByRef data As Variant, ByVal cols As Object, ByVal empKey As String, _
    ByVal clampToRequest As Boolean, ByVal syncHolidays As Boolean, ByVal allowYearMismatch As Boolean, _
    ByRef outHasExisting As Boolean _
) As String
    Dim records As Object, minDt As Date, maxDt As Date
    Dim skippedPre As Long, skippedStatus As Long, skippedZero As Long, fieldMismatch As Boolean
    Dim nonStdCount As Long, nonStdDates As String
    Dim cfg As Worksheet, holidayDutyOn As Boolean, cfgField As Boolean, endLimit As Double, genYear As Long
    Dim keys() As String, kVar As Variant, idx As Long
    Dim rec As Variant, m As Long, d As Long, isHol As Boolean
    Dim actIn As Double, actOut As Double, reqIn As Double, reqOut As Double, extraExclMin As Long
    Dim finalIn As Double, finalOut As Double, clamped As Boolean
    Dim sh As Worksheet, lastRow As Long, targetRow As Long
    Dim curC As Variant, curD As Variant, curE As Variant, curB As String, newB As String
    Dim hasRowData As Boolean, changed As Boolean
    Dim newCount As Long, modCount As Long, sameCount As Long, afterEndCount As Long
    Dim incHolCount As Long, incHolDates As String
    Dim modLines As String, newLines As String, lineTxt As String, tagTxt As String
    Dim monthsTouched As Object, monthNames As String, missingRange As String, header As String

    Set cfg = ThisWorkbook.Worksheets("설정")
    genYear = V33GeneratedYearValue()
    holidayDutyOn = (V34Str(cfg.Range("B6").Value2) = "예")
    cfgField = (V34Str(cfg.Range("B12").Value2) = "예")
    If IsNumeric(cfg.Range("B5").Value2) Then endLimit = CDbl(cfg.Range("B5").Value2) Else endLimit = CDbl(TimeSerial(20, 0, 0))

    V34CollectRecords data, cols, empKey, allowYearMismatch, cfgField, records, minDt, maxDt, skippedPre, skippedStatus, skippedZero, fieldMismatch, nonStdCount, nonStdDates
    outHasExisting = False
    If records.Count = 0 Then
        V34BuildPreviewFromArray = "가져올 유효한 기록이 없습니다."
        Exit Function
    End If

    ReDim keys(0 To records.Count - 1)
    idx = 0
    For Each kVar In records.Keys
        keys(idx) = CStr(kVar)
        idx = idx + 1
    Next kVar
    V34SortStringArray keys

    Set monthsTouched = CreateObject("Scripting.Dictionary")
    For idx = LBound(keys) To UBound(keys)
        rec = records(keys(idx))
        m = CLng(rec(1)): d = CLng(rec(2)): isHol = CBool(rec(3))
        actIn = CDbl(rec(4)): actOut = CDbl(rec(5))
        reqIn = CDbl(rec(6)): reqOut = CDbl(rec(7))
        extraExclMin = CLng(rec(8))
        If Not monthsTouched.Exists(m) Then monthsTouched.Add m, True

        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
        lastRow = V33FixedLast(m)
        targetRow = d + 1
        If targetRow < 2 Or targetRow > lastRow Then GoTo NextPrev
        If IsEmpty(sh.Cells(targetRow, 1).Value2) Then GoTo NextPrev

        If Not V34ApplyClamping(actIn, actOut, reqIn, reqOut, isHol, holidayDutyOn, clampToRequest, finalIn, finalOut, clamped) Then GoTo NextPrev
        If Not isHol And finalOut > endLimit + 0.0000001 Then afterEndCount = afterEndCount + 1
        If isHol And holidayDutyOn Then
            If Round(finalIn * 1440, 0) > 540 Or Round(finalOut * 1440, 0) < 1080 Then
                incHolCount = incHolCount + 1
                If incHolCount <= 5 Then
                    If Len(incHolDates) > 0 Then incHolDates = incHolDates & ", "
                    incHolDates = incHolDates & CStr(m) & "/" & CStr(d)
                End If
            End If
        End If

        curB = V34Str(sh.Cells(targetRow, 2).Value2)
        curC = sh.Cells(targetRow, 3).Value2
        curD = sh.Cells(targetRow, 4).Value2
        curE = sh.Cells(targetRow, 5).Value2
        newB = IIf(syncHolidays, IIf(isHol, "휴일", "평일"), curB)

        hasRowData = (Not IsEmpty(curC)) Or (Not IsEmpty(curD))
        If hasRowData Then outHasExisting = True

        tagTxt = ""
        If clamped Then tagTxt = tagTxt & " [신청보정]"
        If syncHolidays And curB <> newB Then tagTxt = tagTxt & " [휴일:" & curB & "→" & newB & "]"

        If Not hasRowData Then
            newCount = newCount + 1
            lineTxt = CStr(newCount) & ". " & CStr(m) & "/" & Format$(d, "00") & " (" & newB & "): " & _
                      Format$(finalIn, "hh:mm") & "~" & Format$(finalOut, "hh:mm")
            If extraExclMin > 0 Then lineTxt = lineTxt & " (추가제외 " & Format$(TimeSerial(extraExclMin \ 60, extraExclMin Mod 60, 0), "hh:mm") & ")"
            lineTxt = lineTxt & tagTxt
            newLines = newLines & lineTxt & vbCrLf
        Else
            changed = V34TimeDiffers(curC, finalIn) Or V34TimeDiffers(curD, finalOut) Or V34ExclDiffers(curE, extraExclMin) Or (syncHolidays And curB <> newB)
            If changed Then
                modCount = modCount + 1
                lineTxt = CStr(modCount) & ". " & CStr(m) & "/" & Format$(d, "00") & " (" & newB & "): " & _
                          V34FmtTimeOrBlank(curC) & "~" & V34FmtTimeOrBlank(curD)
                If V34ExclDiffers(curE, extraExclMin) Then
                    lineTxt = lineTxt & " [제외:" & V34FmtExclOrNone(curE) & "]"
                End If
                lineTxt = lineTxt & " → " & Format$(finalIn, "hh:mm") & "~" & Format$(finalOut, "hh:mm")
                If V34ExclDiffers(curE, extraExclMin) Then
                    lineTxt = lineTxt & " [제외:" & IIf(extraExclMin > 0, Format$(TimeSerial(extraExclMin \ 60, extraExclMin Mod 60, 0), "hh:mm"), "없음") & "]"
                End If
                lineTxt = lineTxt & tagTxt
                modLines = modLines & lineTxt & vbCrLf
            Else
                sameCount = sameCount + 1
            End If
        End If
NextPrev:
    Next idx

    For m = 1 To 12
        If monthsTouched.Exists(m) Then
            If Len(monthNames) > 0 Then monthNames = monthNames & ", "
            monthNames = monthNames & CStr(m) & "월"
        End If
    Next m

    missingRange = V34FindMissingInRange(records, minDt, maxDt, genYear)

    header = "[" & monthNames & "] 인사랑 가져오기 미리보기" & vbCrLf & _
             "불러온 기간: " & Format$(minDt, "yyyy-mm-dd") & " ~ " & Format$(maxDt, "yyyy-mm-dd") & vbCrLf & _
             "- 신규 입력: " & CStr(newCount) & "건 / 기존값 변경: " & CStr(modCount) & "건 / 기존과 동일: " & CStr(sameCount) & "건" & vbCrLf & _
             "- 반영 열: 출근(C)·퇴근(D)·추가제외(E, 인사랑 환산분)·휴일구분(B)" & vbCrLf & _
             "- 유지 열: 급량조정(I)·비고(J)·급량사용(K:L)"
    If skippedPre > 0 Or skippedStatus > 0 Then
        header = header & vbCrLf & "- 제외 행: 사전 " & CStr(skippedPre) & "건"
        If skippedStatus > 0 Then header = header & ", 미승인/반려 " & CStr(skippedStatus) & "건"
    End If
    If afterEndCount > 0 Then
        header = header & vbCrLf & "- 참고: 설정 종료시각(" & Format$(endLimit, "hh:mm") & ") 이후 퇴근 " & CStr(afterEndCount) & "건"
    End If
    If incHolCount > 0 Then
        header = header & vbCrLf & "- 참고: 휴일근무(09:00~18:00) 미충족으로 휴근 제외 " & CStr(incHolCount) & "건 (" & incHolDates & IIf(incHolCount > 5, " 외", "") & ")"
    End If
    If Len(missingRange) > 0 Then
        header = header & vbCrLf & "※ 확인 필요(불러온 기간 내 엑셀에만 출퇴근 존재): " & missingRange & " (자동 삭제 안 함)"
    End If
    If fieldMismatch Then
        header = header & vbCrLf & "※ 안내: 파일의 현업여부가 현재 설정!B12와 다릅니다. 설정 시트를 확인하세요."
    End If
    If nonStdCount > 0 Then
        header = header & vbCrLf & "※ 주의: 09:00~18:00 외 근무형태(시차·유연근무 등) " & CStr(nonStdCount) & "건 감지 (" & nonStdDates & IIf(nonStdCount > 5, " 외", "") & ") - 본 계산기는 09:00~18:00 정규근무 기준이므로 결과를 별도 확인하세요."
    End If

    If modCount > 0 Then
        header = header & vbCrLf & vbCrLf & "[기존값 변경 내역 - 전체 " & CStr(modCount) & "건 (이전값 → 덮어쓸값)]" & vbCrLf & modLines
    End If
    If newCount > 0 Then
        header = header & vbCrLf & vbCrLf & "[신규 입력 내역 - 전체 " & CStr(newCount) & "건]" & vbCrLf & newLines
    End If
    If modCount = 0 And newCount = 0 Then
        header = header & vbCrLf & vbCrLf & "(모든 대상 날짜가 기존 입력값과 동일합니다.)"
    End If

    V34BuildPreviewFromArray = header
End Function

Private Function V34ImportInsarangArray( _
    ByRef data As Variant, ByVal cols As Object, ByVal empKey As String, _
    ByVal overwriteMode As String, ByVal clampToRequest As Boolean, _
    ByVal syncHolidays As Boolean, ByVal allowYearMismatch As Boolean _
) As String
    Dim records As Object, minDt As Date, maxDt As Date
    Dim skippedPre As Long, skippedStatus As Long, skippedZero As Long, fieldMismatch As Boolean
    Dim nonStdCount As Long, nonStdDates As String
    Dim skippedLeap As Long, skippedExisting As Long, skippedClamped As Long
    Dim weekdayCount As Long, holidayCount As Long, exclCount As Long
    Dim newCount As Long, modCount As Long, sameCount As Long
    Dim clampedCount As Long, clampedDates As String, clamped As Boolean
    Dim afterEndCount As Long, holSyncedCount As Long
    Dim incHolCount As Long, incHolDates As String
    Dim genYear As Long, cfg As Worksheet, holidayDutyOn As Boolean, endLimit As Double, cfgField As Boolean
    Dim monthsTouched As Object, mKey As Variant, m As Long
    Dim snapshots(1 To 12) As Variant, endRows(1 To 12) As Long, sh As Worksheet
    Dim priorEvents As Boolean, oldCalc As XlCalculation, priorUpdating As Boolean
    Dim prepared As Boolean
    Dim keys() As String, kVar As Variant, idx As Long
    Dim rec As Variant, targetRow As Long, d As Long, isHol As Boolean
    Dim actIn As Double, actOut As Double, reqIn As Double, reqOut As Double, extraExclMin As Long
    Dim finalIn As Double, finalOut As Double
    Dim curB As String, newB As String, curC As Variant, curD As Variant, curE As Variant
    Dim hasRowData As Boolean, changed As Boolean
    Dim monthNames As String, missingRange As String, summary As String
    Dim errNum As Long, errDesc As String

    Set cfg = ThisWorkbook.Worksheets("설정")
    genYear = V33GeneratedYearValue()
    holidayDutyOn = (V34Str(cfg.Range("B6").Value2) = "예")
    cfgField = (V34Str(cfg.Range("B12").Value2) = "예")
    If IsNumeric(cfg.Range("B5").Value2) Then endLimit = CDbl(cfg.Range("B5").Value2) Else endLimit = CDbl(TimeSerial(20, 0, 0))

    V34CollectRecords data, cols, empKey, allowYearMismatch, cfgField, records, minDt, maxDt, skippedPre, skippedStatus, skippedZero, fieldMismatch, nonStdCount, nonStdDates

    If records.Count = 0 Then
        V34ImportInsarangArray = "가져올 유효한 기록이 없습니다. (사전 " & CStr(skippedPre) & "건 제외)"
        Exit Function
    End If

    ReDim keys(0 To records.Count - 1)
    idx = 0
    For Each kVar In records.Keys
        keys(idx) = CStr(kVar)
        idx = idx + 1
    Next kVar
    V34SortStringArray keys

    Set monthsTouched = CreateObject("Scripting.Dictionary")
    For idx = LBound(keys) To UBound(keys)
        rec = records(keys(idx))
        m = CLng(rec(1))
        If Not monthsTouched.Exists(m) Then monthsTouched.Add m, True
    Next idx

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

    For idx = LBound(keys) To UBound(keys)
        rec = records(keys(idx))
        m = CLng(rec(1)): d = CLng(rec(2)): isHol = CBool(rec(3))
        actIn = CDbl(rec(4)): actOut = CDbl(rec(5))
        reqIn = CDbl(rec(6)): reqOut = CDbl(rec(7))
        extraExclMin = CLng(rec(8))
        targetRow = d + 1

        Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
        If targetRow < 2 Or targetRow > endRows(m) Then
            skippedLeap = skippedLeap + 1
            GoTo NextRec
        End If
        If IsEmpty(sh.Cells(targetRow, 1).Value2) Then
            skippedLeap = skippedLeap + 1
            GoTo NextRec
        End If

        curB = V34Str(sh.Cells(targetRow, 2).Value2)
        curC = sh.Cells(targetRow, 3).Value2
        curD = sh.Cells(targetRow, 4).Value2
        curE = sh.Cells(targetRow, 5).Value2
        hasRowData = (Not IsEmpty(curC)) Or (Not IsEmpty(curD))

        If LCase$(overwriteMode) = "fill" And hasRowData Then
            skippedExisting = skippedExisting + 1
            GoTo NextRec
        End If

        If Not V34ApplyClamping(actIn, actOut, reqIn, reqOut, isHol, holidayDutyOn, clampToRequest, finalIn, finalOut, clamped) Then
            skippedClamped = skippedClamped + 1
            GoTo NextRec
        End If
        If clamped Then
            clampedCount = clampedCount + 1
            If clampedCount <= 5 Then
                If Len(clampedDates) > 0 Then clampedDates = clampedDates & ", "
                clampedDates = clampedDates & CStr(m) & "/" & CStr(d)
            End If
        End If

        newB = IIf(syncHolidays, IIf(isHol, "휴일", "평일"), curB)
        If Not hasRowData Then
            newCount = newCount + 1
        Else
            changed = V34TimeDiffers(curC, finalIn) Or V34TimeDiffers(curD, finalOut) Or V34ExclDiffers(curE, extraExclMin) Or (syncHolidays And curB <> newB)
            If changed Then modCount = modCount + 1 Else sameCount = sameCount + 1
        End If

        Dim curI As String
        If syncHolidays And curB <> newB Then
            sh.Cells(targetRow, 2).Value2 = newB
            If newB = "휴일" Then
                curI = V34Str(sh.Cells(targetRow, 9).Value2)
                If curI = "오전제외" Or curI = "오후제외" Then sh.Cells(targetRow, 9).ClearContents
            End If
            V34ApplyMealOverrideDVRow sh, targetRow
            holSyncedCount = holSyncedCount + 1
        End If

        sh.Cells(targetRow, 3).Value2 = finalIn
        sh.Cells(targetRow, 4).Value2 = finalOut
        If extraExclMin > 0 And extraExclMin < 1440 Then
            sh.Cells(targetRow, 5).Value2 = CDbl(TimeSerial(extraExclMin \ 60, extraExclMin Mod 60, 0))
            exclCount = exclCount + 1
        Else
            sh.Cells(targetRow, 5).ClearContents
        End If
        ' NEVER touch I(급량조정), J(비고), K:L(급량사용·사용금액)

        If isHol Then
            holidayCount = holidayCount + 1
            If holidayDutyOn Then
                If Round(finalIn * 1440, 0) > 540 Or Round(finalOut * 1440, 0) < 1080 Then
                    incHolCount = incHolCount + 1
                    If incHolCount <= 5 Then
                        If Len(incHolDates) > 0 Then incHolDates = incHolDates & ", "
                        incHolDates = incHolDates & CStr(m) & "/" & CStr(d)
                    End If
                End If
            End If
        Else
            weekdayCount = weekdayCount + 1
            If finalOut > endLimit + 0.0000001 Then afterEndCount = afterEndCount + 1
        End If
NextRec:
    Next idx

    Application.Calculation = oldCalc
    Application.Calculate
    ThisWorkbook.V33CaptureMonths

    If (newCount + modCount) > 0 Then
        Dim uMonths() As Long, uBefore() As Variant, uAfter() As Variant, uEnds() As Long, uIdx As Long
        ReDim uMonths(1 To monthsTouched.Count)
        ReDim uBefore(1 To monthsTouched.Count)
        ReDim uAfter(1 To monthsTouched.Count)
        ReDim uEnds(1 To monthsTouched.Count)
        uIdx = 0
        For Each mKey In monthsTouched.Keys
            uIdx = uIdx + 1
            m = CLng(mKey)
            uMonths(uIdx) = m
            uBefore(uIdx) = snapshots(m)
            uEnds(uIdx) = endRows(m)
            uAfter(uIdx) = V33TypedSnapshot(ThisWorkbook.Worksheets(CStr(m) & "월").Range("A1:N" & (endRows(m) + 4)))
        Next mKey
        V34PushInsarangUndo uMonths, uBefore, uAfter, uEnds
    End If

    Application.EnableEvents = priorEvents
    Application.ScreenUpdating = priorUpdating

    For m = 1 To 12
        If monthsTouched.Exists(m) Then
            If Len(monthNames) > 0 Then monthNames = monthNames & ", "
            monthNames = monthNames & CStr(m) & "월"
        End If
    Next m

    missingRange = V34FindMissingInRange(records, minDt, maxDt, genYear)

    summary = "[" & monthNames & "] 인사랑 가져오기 완료" & vbCrLf & _
              "불러온 기간: " & Format$(minDt, "yyyy-mm-dd") & " ~ " & Format$(maxDt, "yyyy-mm-dd") & vbCrLf & _
              "- 평일 반영: " & CStr(weekdayCount) & "건 / 휴일 반영: " & CStr(holidayCount) & "건" & IIf(holidayDutyOn, " (휴근 집계)", "") & vbCrLf & _
              "- 내역: 신규 " & CStr(newCount) & "건, 변경 " & CStr(modCount) & "건, 동일 " & CStr(sameCount) & "건"
    If clampedCount > 0 Then
        summary = summary & vbCrLf & "- 신청시간 범위 보정(클램핑): " & CStr(clampedCount) & "건 (" & clampedDates & IIf(clampedCount > 5, " 외", "") & ")"
    End If
    If exclCount > 0 Then
        summary = summary & vbCrLf & "- 추가제외(E열) 환산 반영: " & CStr(exclCount) & "건"
    End If
    If holSyncedCount > 0 Then
        summary = summary & vbCrLf & "- 휴일구분 동기화: " & CStr(holSyncedCount) & "건"
    End If
    If afterEndCount > 0 Then
        summary = summary & vbCrLf & "- 참고: 설정 종료시각(" & Format$(endLimit, "hh:mm") & ") 이후 퇴근 " & CStr(afterEndCount) & "건"
    End If
    If incHolCount > 0 Then
        summary = summary & vbCrLf & "- 참고: 휴일근무(09:00~18:00) 미충족으로 휴근 제외 " & CStr(incHolCount) & "건 (" & incHolDates & IIf(incHolCount > 5, " 외", "") & ")"
    End If
    If Len(missingRange) > 0 Then
        summary = summary & vbCrLf & "※ 확인 필요(불러온 기간 내 엑셀에만 출퇴근 존재): " & missingRange
    End If
    If skippedPre > 0 Or skippedStatus > 0 Or skippedExisting > 0 Or skippedClamped > 0 Or skippedLeap > 0 Then
        summary = summary & vbCrLf & "- 제외/건너뜀: 사전 " & CStr(skippedPre) & "건"
        If skippedStatus > 0 Then summary = summary & ", 미승인/반려 " & CStr(skippedStatus) & "건"
        If skippedExisting > 0 Then summary = summary & ", 기존기록 유지 " & CStr(skippedExisting) & "건"
        If skippedClamped > 0 Then summary = summary & ", 신청범위 외 " & CStr(skippedClamped) & "건"
        If skippedLeap > 0 Then summary = summary & ", 윤년/날짜불일치 " & CStr(skippedLeap) & "건"
    End If
    summary = summary & vbCrLf & "- 급량조정(I)·비고(J)·급량사용(K:L)은 기존 상태를 유지했습니다."
    If fieldMismatch Then
        summary = summary & vbCrLf & "※ 안내: 파일의 현업여부가 현재 설정!B12와 다릅니다. 설정 시트를 확인하세요."
    End If
    If nonStdCount > 0 Then
        summary = summary & vbCrLf & "※ 주의: 09:00~18:00 외 근무형태(시차·유연근무 등) " & CStr(nonStdCount) & "건 감지 (" & nonStdDates & IIf(nonStdCount > 5, " 외", "") & ") - 본 계산기는 09:00~18:00 정규근무 기준이므로 결과를 별도 확인하세요."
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
            ThisWorkbook.Worksheets(CStr(m) & "월").Range("A1:N" & (endRows(m) + 4)).Formula = snapshots(m)
            V34ApplyMealOverrideDV ThisWorkbook.Worksheets(CStr(m) & "월"), endRows(m)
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
