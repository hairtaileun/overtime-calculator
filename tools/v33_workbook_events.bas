Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim hit As Range, c As Range, lastRow As Long
    Dim prior As Boolean, n As Long, msg As String, y As Variant, oldYear As Long
    prior = Application.EnableEvents
    On Error GoTo Failed
    If Sh.Name = "설정" Then
        Set hit = Application.Intersect(Target, Sh.Range("B1"))
        If hit Is Nothing Then Exit Sub
        y = Sh.Range("B1").Value2
        oldYear = Sh.Range("B15").Value2
        Application.EnableEvents = False
        Sh.Range("B1").Value2 = oldYear
        Application.EnableEvents = prior
        If IsError(y) Or Not IsNumeric(y) Then Exit Sub
        If y < 1901 Or y > 9998 Or y <> Fix(y) Then Exit Sub
        If CLng(y) <> oldYear Then V33RequestReset CLng(y)
        Exit Sub
    ElseIf Sh.Name = "급량" Then
        Set hit = Application.Intersect(Target, Sh.Range("A2:A1048576"))
        If Not hit Is Nothing Then
            Application.EnableEvents = False
            V33UpdateVendors Sh, hit
        End If
    Else
        lastRow = V33LastRow(Sh)
        If lastRow = 0 Then Exit Sub
        Set hit = Application.Intersect(Target, Sh.Range("B2:B" & lastRow))
        If hit Is Nothing Then Exit Sub
        Application.EnableEvents = False
        If v33DayTypes Is Nothing Then
            For Each c In hit.Cells
                V33Reset Sh, c.Row
            Next c
            V33CaptureDayTypes
        Else
            For Each c In hit.Cells
                V33Update Sh, c.Row
            Next c
        End If
    End If
    Application.EnableEvents = prior
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    Application.EnableEvents = prior
    Err.Raise n, "Workbook_SheetChange", msg
End Sub

Public Sub V33CaptureVendors()
    Dim sh As Worksheet, r As Long, lastRow As Long
    Set sh = Me.Worksheets("급량")
    Set v33Vendors = CreateObject("Scripting.Dictionary")
    lastRow = sh.ListObjects("V33Ledger").Range.Rows.Count
    For r = 2 To lastRow
        v33Vendors(CStr(r)) = CStr(sh.Cells(r, 1).Value2)
    Next r
End Sub

Private Sub V33UpdateVendors(ByVal sh As Worksheet, ByVal hit As Range)
    Dim c As Range, r As Long, lastRow As Long, m As Long, j As Range
    Dim prev As String, cur As String, monthSheet As Worksheet, t As ListObject
    Dim hasHistory As Boolean, oldValues As Object, names As Object, k As Variant
    Dim oldNames As Object, removed As String, missingCount As Long, duplicate As Boolean
    Set t = sh.ListObjects("V33Ledger")
    If v33Vendors Is Nothing Then
        V33CaptureVendors
        Exit Sub
    End If
    lastRow = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
    If lastRow > t.Range.Rows.Count Then t.Resize sh.Range("A1:Q" & lastRow)
    lastRow = t.Range.Rows.Count
    Set hit = Application.Intersect(hit, sh.Range("A2:A" & lastRow))
    If hit Is Nothing Then Exit Sub
    Set names = CreateObject("Scripting.Dictionary")
    names.CompareMode = vbTextCompare
    For r = 2 To lastRow
        cur = CStr(sh.Cells(r, 1).Value2)
        If Len(cur) > 0 Then
            If names.Exists(cur) Then
                duplicate = True
            Else
                names.Add cur, True
            End If
        End If
    Next r
    ' Compare name sets, not row positions: sorting may move table rows.
    Set oldNames = CreateObject("Scripting.Dictionary")
    oldNames.CompareMode = vbTextCompare
    For Each k In v33Vendors.Keys
        prev = CStr(v33Vendors(k))
        If Len(prev) > 0 Then oldNames(prev) = True
    Next k
    For Each k In oldNames.Keys
        If Not names.Exists(k) Then
            missingCount = missingCount + 1
            removed = CStr(k)
        End If
    Next k
    If duplicate Then GoTo Reject
    If missingCount = 0 And names.Count = oldNames.Count Then
        ' A reorder (or case-only edit) leaves exact matching records valid.
        V33CaptureVendors
        Exit Sub
    End If
    ' Refuse ambiguous bulk renames/deletions of any existing vendor.
    For Each c In hit.Cells
        prev = ""
        If hit.CountLarge = 1 Then
            If missingCount > 1 Then GoTo Reject
            If missingCount = 1 Then prev = removed
        ElseIf v33Vendors.Exists(CStr(c.Row)) Then
            prev = v33Vendors(CStr(c.Row))
        End If
        cur = CStr(c.Value2)
        If Len(prev) > 0 And StrComp(prev, cur, vbBinaryCompare) <> 0 Then
            If hit.CountLarge > 1 Then GoTo Reject
            hasHistory = Application.CountA(sh.Range("B" & c.Row & ":N" & c.Row)) > 0
            For m = 1 To 12
                Set monthSheet = Me.Worksheets(CStr(m) & "월")
                For Each j In monthSheet.Range("J2:J" & V33LastRow(monthSheet))
                    If StrComp(CStr(j.Value2), prev, vbTextCompare) = 0 Then hasHistory = True
                Next j
            Next m
            If Len(cur) = 0 And hasHistory Then GoTo Reject
            If Len(cur) > 0 Then
                For m = 1 To 12
                    Set monthSheet = Me.Worksheets(CStr(m) & "월")
                    For Each j In monthSheet.Range("J2:J" & V33LastRow(monthSheet))
                        If StrComp(CStr(j.Value2), prev, vbTextCompare) = 0 Then j.Value2 = cur
                    Next j
                Next m
            End If
        End If
    Next c
    ' Ensure newly extended rows have calculated columns even if Excel autofill is disabled.
    sh.Range("O2:O" & lastRow).FormulaR1C1 = sh.Range("O2").FormulaR1C1
    sh.Range("P2:P" & lastRow).FormulaR1C1 = sh.Range("P2").FormulaR1C1
    V33CaptureVendors
    Exit Sub
Reject:
    For Each c In hit.Cells
        If hit.CountLarge = 1 And missingCount = 1 Then
            c.Value2 = removed
        ElseIf hit.CountLarge = 1 And missingCount = 0 Then
            c.ClearContents
        ElseIf v33Vendors.Exists(CStr(c.Row)) Then
            c.Value2 = v33Vendors(CStr(c.Row))
        Else
            c.ClearContents
        End If
    Next c
    V33CaptureVendors
End Sub
