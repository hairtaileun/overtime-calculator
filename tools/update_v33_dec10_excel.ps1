#Requires -Version 7.0
# Desktop Excel + already-authorized VBA project access required.
# Original is never overwritten. Test a disposable copy before releasing candidate.
param(
 [string]$Source=(Join-Path $PSScriptRoot '../2026초과v3.3.xlsm'),
 [string]$Output=(Join-Path $PSScriptRoot '../build/2026초과v3.3.xlsm')
)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
$dst=[IO.Path]::GetFullPath($Output)
if ($src -eq $dst -or (Test-Path -LiteralPath $dst)) { throw 'Choose a new output path' }
if ((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ne '1a5f1cc9cd28d68c3e8151c838b97a62bd37396ad77c2066f730cdc7b6d8d716') { throw 'Unexpected source digest' }
$dir=Split-Path -Parent $dst
[IO.Directory]::CreateDirectory($dir)|Out-Null
$tmp=Join-Path $dir ('.candidate-'+[Guid]::NewGuid().ToString('N')+'.xlsm')
$test=Join-Path $dir ('.test-'+[Guid]::NewGuid().ToString('N')+'.xlsm')
Copy-Item -LiteralPath $src -Destination $tmp
$xl=$null; $wb=$null; $security=$null
function Check($ok,[string]$label) { if (-not $ok) { throw "FAIL: $label" } }
function Near($actual,[double]$expected,[string]$label) {
 Check (($null -ne $actual) -and ([Math]::Abs([double]$actual-$expected) -lt 1e-7)) $label
}
function LastRow([int]$m) {
 if ($m -eq 2) {return 30}
 if ($m -in 4,6,9,11) {return 31}
 return 32
}
$events=@'
Private Function V33LastRow(ByVal sh As Object) As Long
    Dim m As Long
    If TypeName(sh) <> "Worksheet" Then Exit Function
    For m = 1 To 12
        If sh.Name = CStr(m) & ChrW(&HC6D4) Then
            Select Case m
                Case 2: V33LastRow = 30
                Case 4, 6, 9, 11: V33LastRow = 31
                Case Else: V33LastRow = 32
            End Select
            Exit Function
        End If
    Next m
End Function

Private Function V33Key(ByVal sh As Object, ByVal r As Long) As String
    V33Key = sh.CodeName & ":" & CStr(r)
End Function

Public Sub V33CaptureDayTypes()
    Dim sh As Worksheet, r As Long
    Set v33DayTypes = CreateObject("Scripting.Dictionary")
    For Each sh In Me.Worksheets
        For r = 2 To V33LastRow(sh)
            v33DayTypes(V33Key(sh, r)) = CStr(sh.Cells(r, 2).Value2)
        Next r
    Next sh
End Sub

Private Sub V33Reset(ByVal sh As Object, ByVal r As Long)
    sh.Cells(r, 5).Formula = "=IF($B" & r & "=""" & ChrW(&HD3C9) & ChrW(&HC77C) & """,TIME(1,0,0),0)"
End Sub

Private Sub V33Update(ByVal sh As Object, ByVal r As Long)
    Dim k As String, currentType As String
    k = V33Key(sh, r)
    currentType = CStr(sh.Cells(r, 2).Value2)
    If Not v33DayTypes.Exists(k) Then
        V33Reset sh, r
    ElseIf v33DayTypes(k) <> currentType Then
        V33Reset sh, r
    End If
    v33DayTypes(k) = currentType
End Sub

Public Sub V33ReconcileDayTypes()
    Dim sh As Worksheet, r As Long
    Dim prior As Boolean, n As Long, msg As String
    prior = Application.EnableEvents
    On Error GoTo Failed
    If v33DayTypes Is Nothing Then Exit Sub
    Application.EnableEvents = False
    For Each sh In Me.Worksheets
        For r = 2 To V33LastRow(sh)
            V33Update sh, r
        Next r
    Next sh
    Application.EnableEvents = prior
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    Application.EnableEvents = prior
    Err.Raise n, "V33ReconcileDayTypes", msg
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim hit As Range, c As Range, lastRow As Long
    Dim prior As Boolean, n As Long, msg As String
    lastRow = V33LastRow(Sh)
    If lastRow = 0 Then Exit Sub
    Set hit = Application.Intersect(Target, Sh.Range("B2:B" & lastRow))
    If hit Is Nothing Then Exit Sub
    prior = Application.EnableEvents
    On Error GoTo Failed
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
    Application.EnableEvents = prior
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    Application.EnableEvents = prior
    Err.Raise n, "Workbook_SheetChange", msg
End Sub
'@
$wrapper=@'
Public Sub RegenerateAllMonthB()
    Dim n As Long, msg As String
    ThisWorkbook.V33CaptureDayTypes
    On Error GoTo Failed
    RegenerateAllMonthBCore
    ThisWorkbook.V33ReconcileDayTypes
    Exit Sub
Failed:
    n = Err.Number: msg = Err.Description
    ThisWorkbook.V33ReconcileDayTypes
    Err.Raise n, "RegenerateAllMonthB", msg
End Sub
'@
try {
 $xl=New-Object -ComObject Excel.Application
 $xl.Visible=$false; $xl.DisplayAlerts=$false
 $security=$xl.AutomationSecurity
 $xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($tmp,0,$false)
 $project=$wb.VBProject
 $mod=$project.VBComponents.Item($wb.CodeName).CodeModule
 $code=$mod.Lines(1,$mod.CountOfLines)
 Check ($code -match '(?im)^\s*Private Sub Workbook_Open\(\)\s*$') 'existing open event'
 Check ($code -notmatch '(?i)Workbook_SheetChange|V33CaptureDayTypes') 'no event conflict'
 $mod.InsertLines($mod.CountOfDeclarationLines+1,'Private v33DayTypes As Object')
 $mod.InsertLines($mod.ProcBodyLine('Workbook_Open',0)+1,'    V33CaptureDayTypes')
 # Insert after the last line (AddFromString would insert before the first procedure).
 $mod.InsertLines($mod.CountOfLines+1,$events)
 $mod=$project.VBComponents.Item('Module1').CodeModule
 $code=$mod.Lines(1,$mod.CountOfLines)
 Check ([regex]::Matches($code,'(?im)^\s*Public Sub RegenerateAllMonthB\(\)\s*$').Count -eq 1) 'regeneration entry'
 $mod.ReplaceLine($mod.ProcBodyLine('RegenerateAllMonthB',0),'Private Sub RegenerateAllMonthBCore()')
 $mod.InsertLines($mod.CountOfLines+1,$wrapper)
 $cfg=$wb.Worksheets.Item('설정')
 Near $cfg.Range('B2').Value2 8 'existing daily cap'
 Near $cfg.Range('B7').Value2 25 'monthly meal default'
 Near $cfg.Range('B9').Value2 60 'quarterly meal default'
 $cfg.Range('B10').Validation.Delete()
 $cfg.Range('B10').Validation.Add(3,1,1,('현업'+[string]$xl.International(5)+'비현업'))
 $cfg.Range('B10').Validation.IgnoreBlank=$false
 $cfg.Range('B10').Validation.ShowError=$true
 $cfg.Range('B10').Validation.ErrorMessage='현업 또는 비현업을 선택하세요.'
 $cfg.Range('B10').Value2='비현업'
 $days=0; $changed=0
 for ($m=1;$m -le 12;$m++) {
  $sh=$wb.Worksheets.Item($m.ToString()+'월')
  $last=LastRow $m
  for ($r=2;$r -le $last;$r++) {
   $sh.Cells.Item($r,5).Formula=('=IF($B{0}="평일",TIME(1,0,0),0)' -f $r)
   $days++
  }
  foreach ($c in $sh.UsedRange.SpecialCells(-4123).Cells) {
   $f=[string]$c.Formula
   if ($f.Contains('$B$10="예"')) {
    $c.Formula=$f.Replace('$B$10="예"','$B$10="현업"')
    $changed++
   }
  }
 }
 Check ($days -eq 366) '366 exclusion formulas'
 Check ($changed -eq 44) '44 duty formulas (12 caps + 4x8 quarter)'
 $xl.CalculateFullRebuild()
 $wb.Save(); $wb.Close($false); $wb=$null
 Copy-Item -LiteralPath $tmp -Destination $test
 # Isolated Excel instance, candidate derives from pinned verified input.
 $xl.AutomationSecurity=1
 $xl.EnableEvents=$true
 $wb=$xl.Workbooks.Open($test,0,$false)
 $cfg=$wb.Worksheets.Item('설정')
 foreach ($year in 2026,2028) {
  $cfg.Range('B1').Value2=[double]$year
  $xl.Run("'$($wb.Name)'!RegenerateAllMonthB") | Out-Null
  $xl.CalculateFullRebuild()
  for ($m=1;$m -le 12;$m++) {
   $sh=$wb.Worksheets.Item($m.ToString()+'월')
   $last=LastRow $m
   for ($r=2;$r -le $last;$r++) {
    if ($year -eq 2026 -and $m -eq 2 -and $r -eq 30) {
     Check ([string]::IsNullOrEmpty([string]$sh.Cells.Item($r,1).Value2)) 'nonleap Feb29 blank'
     $b=$sh.Cells.Item($r,2); $e=$sh.Cells.Item($r,5)
     $b.Value2='평일'; $e.Value2=0.0625; $b.Value2='휴일'
     Check $e.HasFormula 'nonleap Feb29 holiday formula'; Near $e.Value2 0 'nonleap Feb29 holiday exclusion'
     $e.Value2=0.0625; $b.Value2='평일'
     Check $e.HasFormula 'nonleap Feb29 weekday formula'; Near $e.Value2 (1/24) 'nonleap Feb29 weekday exclusion'
     $b.ClearContents()
     continue
    }
    $b=$sh.Cells.Item($r,2); $e=$sh.Cells.Item($r,5)
    $b.Value2='평일'; $e.Value2=0.0625; $b.Value2='휴일'
    Check $e.HasFormula "holiday formula $year/$m/$r"
    Near $e.Value2 0 'holiday exclusion'
    $e.Value2=0.0625; $b.Value2='평일'
    Check $e.HasFormula "weekday formula $year/$m/$r"
    Near $e.Value2 (1/24) 'weekday exclusion'
   }
  }
 }
 $sh=$wb.Worksheets.Item('1월')
 $sh.Range('B2').Value2='평일'; $sh.Range('E2').Value2=0.0625
 $sh.Range('B2').Value2='평일'
 Near $sh.Range('E2').Value2 0.0625 'same type retains manual value'
 $xl.Run("'$($wb.Name)'!RegenerateAllMonthB") | Out-Null
 Check ($sh.Range('B2').Value2 -eq '휴일') '2028 Jan1 Saturday'
 Check $sh.Range('E2').HasFormula 'regeneration restores formula'
 Near $sh.Range('E2').Value2 0 'regeneration restores holiday'
 # Actual attendance yields 30 meal occurrences/month, not injected totals.
 $cfg.Range('B6').Value2='예'; $cfg.Range('B9').Value2=60
 for ($m=1;$m -le 12;$m++) {
  $sh=$wb.Worksheets.Item($m.ToString()+'월')
  for ($r=2;$r -le 16;$r++) {
   $sh.Cells.Item($r,2).Value2='평일'
   $sh.Cells.Item($r,5).Formula=('=IF($B{0}="평일",TIME(1,0,0),0)' -f $r)
   $sh.Cells.Item($r,3).Value2=7/24; $sh.Cells.Item($r,4).Value2=20/24
  }
 }
 foreach ($mode in '현업','비현업') {
  $cfg.Range('B10').Value2=$mode
  foreach ($cap in 25,20) {
   $cfg.Range('B7').Value2=[double]$cap
   $xl.CalculateFullRebuild()
   for ($q=3;$q -le 12;$q+=3) {
    $sh=$wb.Worksheets.Item($q.ToString()+'월')
    Near $sh.Range('M10').Value2 $cap 'quarter month1'
    Near $sh.Range('M11').Value2 $cap 'quarter month2'
    Near $sh.Range('M12').Value2 (60-2*$cap) 'quarter month3'
    Near $sh.Range('M13').Value2 60 'quarter accepted'
    Near $sh.Range('M15').Value2 (3*$cap-60) 'quarter-only excess'
    if ($mode -eq '현업') {
     Check ([string]::IsNullOrEmpty([string]$sh.Range('M5').Value2)) 'field quarter disabled'
    } else { Near $sh.Range('M1').Value2 (177/24) 'nonfield quarter enabled' }
   }
  }
 }
 $sh=$wb.Worksheets.Item('1월')
 $sh.Range('B2').Value2='휴일'; $sh.Range('C2').Value2=6/24
 $sh.Range('D2').Value2=23/24; $sh.Range('E2').Value2=0
 foreach ($cap in 4,8,12) {
  $cfg.Range('B2').Value2=[double]$cap
  $xl.CalculateFullRebuild()
  Near $sh.Range('F2').Value2 ($cap/24) "daily cap $cap"
 }
 $sh.Range('B2').Value2='평일'; $sh.Range('E2').Value2=0.0625
 $wb.Save(); $wb.Close($false)
 $wb=$xl.Workbooks.Open($test,0,$false)
 $sh=$wb.Worksheets.Item('1월')
 Near $sh.Range('E2').Value2 0.0625 'manual value survives save/reopen'
 $sh.Range('B2').Value2='휴일'
 Check $sh.Range('E2').HasFormula 'event survives save/reopen'
 Near $sh.Range('E2').Value2 0 'restored exclusion'
 $wb.Close($false); $wb=$null
 Move-Item -LiteralPath $tmp -Destination $dst
 Get-FileHash -LiteralPath $dst -Algorithm SHA256
 Write-Host "VERIFIED_CANDIDATE=$dst"
} finally {
 if ($null -ne $wb) {try {$wb.Close($false)} catch {}}
 if ($null -ne $xl) {
  if ($null -ne $security) {try {$xl.AutomationSecurity=$security} catch {}}
  try {$xl.Quit()} catch {}
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)
 }
 foreach ($p in @($tmp,$test)) {
  if (Test-Path -LiteralPath $p) {Remove-Item -LiteralPath $p -Force}
 }
 [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
