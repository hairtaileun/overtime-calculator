Option Explicit

'==============================================================================
' v3.4 Multi-step Undo (Ctrl+Z) & Redo (Ctrl+Y) Manager
' - Supports up to 50 steps across 1~12월 edits, 설정!B1:B15, 급량 fast edits,
'   and batch 인사랑 가져오기 (entire import undone/redone in one Ctrl+Z/Ctrl+Y).
' - Scopes Ctrl+Z / Ctrl+Y strictly to ThisWorkbook via Activate/Deactivate/Close
'   so other open Excel workbooks keep their native Undo/Redo untouched.
' - Also wires Application.OnUndo for the Quick Access Toolbar Undo button.
' - 100% Excel 2016/2019/2021/365 compatible (.Formula only, no .Formula2).
'==============================================================================

Private Const V34_UNDO_MAX As Long = 50
Private v34UndoStack As Collection
Private v34RedoStack As Collection
Private v34PendingRearm As Double
Public V34UndoInProgress As Boolean

Public Sub V34BindUndoKeys()
    On Error Resume Next
    Application.OnKey "^z", "'" & ThisWorkbook.name & "'!V34UndoLast"
    Application.OnKey "^y", "'" & ThisWorkbook.name & "'!V34RedoLast"
    On Error GoTo 0
    V34ArmRibbonUndo
End Sub

Public Sub V34UnbindUndoKeys()
    On Error Resume Next
    If v34PendingRearm > 0 Then
        Application.OnTime EarliestTime:=v34PendingRearm, Procedure:="'" & ThisWorkbook.name & "'!V34ArmRibbonUndo", Schedule:=False
        v34PendingRearm = 0
    End If
    Application.OnKey "^z"
    Application.OnKey "^y"
    On Error GoTo 0
End Sub

Public Sub V34ClearUndoHistory()
    Set v34UndoStack = New Collection
    Set v34RedoStack = New Collection
End Sub

Public Function V34UndoDepth() As Long
    If v34UndoStack Is Nothing Then Exit Function
    V34UndoDepth = v34UndoStack.Count
End Function

Public Function V34RedoDepth() As Long
    If v34RedoStack Is Nothing Then Exit Function
    V34RedoDepth = v34RedoStack.Count
End Function

Public Sub V34ArmRibbonUndo()
    v34PendingRearm = 0
    On Error Resume Next
    If Not v34UndoStack Is Nothing Then
        If v34UndoStack.Count > 0 Then
            Dim topEntry As Variant
            topEntry = v34UndoStack(v34UndoStack.Count)
            Application.OnUndo "실행 취소: " & CStr(topEntry(1)), "'" & ThisWorkbook.name & "'!V34UndoLast"
        End If
    End If
    If Not v34RedoStack Is Nothing Then
        If v34RedoStack.Count > 0 Then
            Dim topRedo As Variant
            topRedo = v34RedoStack(v34RedoStack.Count)
            Application.OnRepeat "다시 실행: " & CStr(topRedo(1)), "'" & ThisWorkbook.name & "'!V34RedoLast"
        End If
    End If
    On Error GoTo 0
End Sub

Private Sub V34ScheduleRearm()
    V34ArmRibbonUndo
    If Application.Visible Then
        On Error Resume Next
        If v34PendingRearm > 0 Then
            Application.OnTime EarliestTime:=v34PendingRearm, Procedure:="'" & ThisWorkbook.name & "'!V34ArmRibbonUndo", Schedule:=False
        End If
        v34PendingRearm = Now + TimeSerial(0, 0, 0)
        Application.OnTime EarliestTime:=v34PendingRearm, Procedure:="'" & ThisWorkbook.name & "'!V34ArmRibbonUndo"
        On Error GoTo 0
    End If
End Sub

Private Sub V34PushEntry(ByVal kind As String, ByVal label As String, ByVal payload As Variant)
    If V34UndoInProgress Then Exit Sub
    If v34UndoStack Is Nothing Then Set v34UndoStack = New Collection
    Set v34RedoStack = New Collection
    Do While v34UndoStack.Count >= V34_UNDO_MAX
        v34UndoStack.Remove 1
    Loop
    v34UndoStack.Add Array(kind, label, payload)
    V34ArmRibbonUndo
End Sub

' Month edit entry: cellsArr is 1-based array of Array(row, col, beforeTyped, afterTyped)
Public Sub V34PushMonthUndo(ByVal sheetName As String, ByVal cellsArr As Variant, ByVal hasColB As Boolean)
    If Not IsArray(cellsArr) Then Exit Sub
    V34PushEntry "month", sheetName & " 입력", Array(sheetName, cellsArr, hasColB)
End Sub

' Settings edit entry: beforeArr / afterArr are 15x1 typed snapshots of B1:B15
Public Sub V34PushSettingsUndo(ByVal beforeArr As Variant, ByVal afterArr As Variant, ByVal switchesChanged As Boolean)
    V34PushEntry "settings", "설정 변경", Array(beforeArr, afterArr, switchesChanged)
End Sub

' Ledger fast edit entry: cellsArr is 1-based array of Array(row, col, beforeTyped, afterTyped)
Public Sub V34PushLedgerUndo(ByVal cellsArr As Variant)
    If Not IsArray(cellsArr) Then Exit Sub
    V34PushEntry "ledger", "급량 장부 입력", cellsArr
End Sub

' Insarang batch import entry: monthsArr(1..k), beforeSnaps(1..k), afterSnaps(1..k), endRowsArr(1..k)
Public Sub V34PushInsarangUndo(ByVal monthsArr As Variant, ByVal beforeSnaps As Variant, ByVal afterSnaps As Variant, ByVal endRowsArr As Variant)
    If Not IsArray(monthsArr) Then Exit Sub
    V34PushEntry "insarang", "인사랑 가져오기", Array(monthsArr, beforeSnaps, afterSnaps, endRowsArr)
End Sub

Public Sub V34UndoLast()
    Dim entry As Variant
    If Not ActiveWorkbook Is ThisWorkbook Then
        On Error Resume Next
        Application.Undo
        On Error GoTo 0
        Exit Sub
    End If
    If V34UndoInProgress Then Exit Sub
    If v34UndoStack Is Nothing Then Exit Sub
    If v34UndoStack.Count = 0 Then Exit Sub

    entry = v34UndoStack(v34UndoStack.Count)
    v34UndoStack.Remove v34UndoStack.Count

    V34ApplyUndoEntry entry, True

    If v34RedoStack Is Nothing Then Set v34RedoStack = New Collection
    Do While v34RedoStack.Count >= V34_UNDO_MAX
        v34RedoStack.Remove 1
    Loop
    v34RedoStack.Add entry
    V34ScheduleRearm
End Sub

Public Sub V34RedoLast()
    Dim entry As Variant
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If V34UndoInProgress Then Exit Sub
    If v34RedoStack Is Nothing Then Exit Sub
    If v34RedoStack.Count = 0 Then Exit Sub

    entry = v34RedoStack(v34RedoStack.Count)
    v34RedoStack.Remove v34RedoStack.Count

    V34ApplyUndoEntry entry, False

    If v34UndoStack Is Nothing Then Set v34UndoStack = New Collection
    Do While v34UndoStack.Count >= V34_UNDO_MAX
        v34UndoStack.Remove 1
    Loop
    v34UndoStack.Add entry
    V34ScheduleRearm
End Sub

Private Sub V34ApplyUndoEntry(ByVal entry As Variant, ByVal isUndo As Boolean)
    Dim kind As String, payload As Variant
    Dim priorEvents As Boolean, oldCalc As XlCalculation, priorUpdating As Boolean
    Dim idx As Long, item As Variant, sh As Worksheet, cfg As Worksheet, led As Worksheet
    Dim targetVal As Variant, r As Long, c As Long, m As Long
    Dim monthsArr As Variant, snaps As Variant, endRowsArr As Variant

    kind = CStr(entry(0))
    payload = entry(2)

    priorEvents = Application.EnableEvents
    oldCalc = Application.Calculation
    priorUpdating = Application.ScreenUpdating
    V34UndoInProgress = True
    On Error GoTo Cleanup

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    Select Case kind
        Case "month"
            Set sh = ThisWorkbook.Worksheets(CStr(payload(0)))
            Dim cellsArr As Variant, hasColB As Boolean
            cellsArr = payload(1)
            hasColB = CBool(payload(2))
            For idx = LBound(cellsArr) To UBound(cellsArr)
                item = cellsArr(idx)
                r = CLng(item(0)): c = CLng(item(1))
                If isUndo Then targetVal = item(2) Else targetVal = item(3)
                sh.Cells(r, c).Formula = targetVal
            Next idx
            If hasColB Then
                For idx = LBound(cellsArr) To UBound(cellsArr)
                    item = cellsArr(idx)
                    If CLng(item(1)) = 2 Then V34ApplyMealOverrideDVRow sh, CLng(item(0))
                Next idx
            End If
            ThisWorkbook.V33SyncMonthCache sh

        Case "settings"
            Set cfg = ThisWorkbook.Worksheets("설정")
            Dim arr As Variant, swChanged As Boolean
            If isUndo Then arr = payload(0) Else arr = payload(1)
            swChanged = CBool(payload(2))
            cfg.Range("B1:B15").Formula = arr
            cfg.Range("B15").NumberFormat = ";;;"
            V34SyncConservativeCheckbox cfg
            ThisWorkbook.V33CaptureSettings
            If swChanged Then V33FormatCompactSummaries

        Case "ledger"
            Set led = ThisWorkbook.Worksheets("급량")
            For idx = LBound(payload) To UBound(payload)
                item = payload(idx)
                r = CLng(item(0)): c = CLng(item(1))
                If isUndo Then targetVal = item(2) Else targetVal = item(3)
                led.Cells(r, c).Formula = targetVal
            Next idx
            ThisWorkbook.V33CaptureVendors

        Case "insarang"
            Application.Calculation = xlCalculationManual
            monthsArr = payload(0)
            If isUndo Then snaps = payload(1) Else snaps = payload(2)
            endRowsArr = payload(3)
            For idx = LBound(monthsArr) To UBound(monthsArr)
                m = CLng(monthsArr(idx))
                Set sh = ThisWorkbook.Worksheets(CStr(m) & "월")
                sh.Range("A1:N" & (CLng(endRowsArr(idx)) + 4)).Formula = snaps(idx)
                V34ApplyMealOverrideDV sh, CLng(endRowsArr(idx))
            Next idx
            Application.Calculation = oldCalc
            Application.Calculate
            ThisWorkbook.V33CaptureMonths
    End Select

Cleanup:
    If Application.Calculation <> oldCalc Then Application.Calculation = oldCalc
    V34UndoInProgress = False
    Application.EnableEvents = priorEvents
    Application.ScreenUpdating = priorUpdating
End Sub
