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
$tmp=Join-Path $dir ('candidate-'+[Guid]::NewGuid().ToString('N')+'.xlsm')
$test=Join-Path $dir ('test-'+[Guid]::NewGuid().ToString('N')+'.xlsm')
# The old v3.3 reference fails native Excel Open on the original work PC.
# Rebuild through Excel from the pinned native-openable v3.2, using the old
# v3.3 XML as an exact specification of the intentional calculation changes.
$v32=Join-Path (Split-Path -Parent $src) '2026초과v3.2.xlsm'
if ((Get-FileHash -LiteralPath $v32 -Algorithm SHA256).Hash -ne 'e509d16a4dc832e26dd2f143f80b7ebc13dd3abd7c4b25e20df69fe05b0c3d80') {throw 'Unexpected v3.2 source digest'}
Copy-Item -LiteralPath $v32 -Destination $tmp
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
function Read-ZipXml($zip,[string]$name) {
 $entry=$zip.GetEntry($name)
 if ($null -eq $entry) {throw "Missing reference XML: $name"}
 $reader=[IO.StreamReader]::new($entry.Open())
 try {return [xml]$reader.ReadToEnd()} finally {$reader.Dispose()}
}
function RefCell($xml,[string]$addr) {
 $node=$xml.SelectSingleNode("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c' and @r='$addr']")
 if($null -eq $node){throw "Missing reference cell: $addr"}
 return $node
}
function RefFormula($xml,[string]$addr) {
 $node=(RefCell $xml $addr).SelectSingleNode("*[local-name()='f']")
 if($null -eq $node -or [string]::IsNullOrEmpty($node.InnerText)){throw "Missing explicit reference formula: $addr"}
 return '='+$node.InnerText
}
function RefLabel($xml,[string]$addr) {
 $node=(RefCell $xml $addr).SelectSingleNode("*[local-name()='is']/*[local-name()='t']")
 if($null -eq $node){throw "Missing reference label: $addr"}
 return $node.InnerText
}
function Copy-Cell($sh,[string]$from,[string]$to) {
 $sh.Range($from).Copy($sh.Range($to))
}
function Initialize-V33Native($wb,[string]$reference) {
 Add-Type -AssemblyName System.IO.Compression.FileSystem
 $zip=[IO.Compression.ZipFile]::OpenRead($reference)
 try{
  # Insert all columns first so Excel updates cross-sheet references itself.
  for($m=1;$m -le 12;$m++){
   $sh=$wb.Worksheets.Item($m.ToString()+'월')
   $sh.Range('E:E').Insert(-4161) | Out-Null
   $sh.Range('E:E').ColumnWidth=11
  }
  $cfg=$wb.Worksheets.Item('설정')
  Copy-Cell $cfg 'A8' 'A9'; Copy-Cell $cfg 'B8' 'B9'
  Copy-Cell $cfg 'A6' 'A10'; Copy-Cell $cfg 'B6' 'B10'
  $cfg.Range('B7').Value2=25
  $cfg.Range('A9').Value2='분기급량상한'; $cfg.Range('B9').Value2=60
  $cfg.Range('A10').Value2='현업여부'; $cfg.Range('B10').Value2='아니오'
  $help=0
  foreach($cell in $cfg.UsedRange.Cells){
   $value=$cell.Value2
   if($value -is [string] -and $value.Contains('**1시간 공제 현업, 비현업 모두적용됩니다.')){
    $cell.Value2=$value.Replace('**1시간 공제 현업, 비현업 모두적용됩니다.','**제외시간은 월별 E열에서 날짜별 수정 가능합니다. 평일 기본 1:00, 휴일 기본 0:00.')
    $help++
   }
  }
  Check ($help -eq 1) 'updated original exclusion help'
  for($m=1;$m -le 12;$m++){
   $sh=$wb.Worksheets.Item($m.ToString()+'월')
   $xml=Read-ZipXml $zip ('xl/worksheets/sheet'+($m+2)+'.xml')
   $last=LastRow $m
   $sum=$last+1
   # Native Copy(destination) preserves source styles without using clipboard.
   Copy-Cell $sh 'F1' 'E1'
   $sh.Range('E1').Value2='제외시간'
   Copy-Cell $sh ("F2:F"+$last) ("E2:E"+$last)
   for($row=2;$row -le $last;$row++){
    $sh.Range('E'+$row).Formula=RefFormula $xml ('E'+$row)
    $sh.Range('F'+$row).Formula=RefFormula $xml ('F'+$row)
   }
   foreach($row in ($sum+1),($sum+2)){
    $sh.Range('F'+$row).Formula=RefFormula $xml ('F'+$row)
   }
   foreach($row in $sum,($sum+1),($sum+2)){
    $sh.Range('H'+$row).Formula=RefFormula $xml ('H'+$row)
   }
   $label=if($m%3 -eq 0){'L1'}else{'D'+$sum}
   foreach($row in 17,18){
    Copy-Cell $sh $label ('L'+$row)
    Copy-Cell $sh ('F'+$sum) ('M'+$row)
    $sh.Range('L'+$row).Value2=RefLabel $xml ('L'+$row)
    $sh.Range('M'+$row).Formula=RefFormula $xml ('M'+$row)
   }
   if($m%3 -eq 0){
    for($row=1;$row -le 7;$row++){
     $sh.Range('M'+$row).Formula=RefFormula $xml ('M'+$row)
    }
    for($row=9;$row -le 16;$row++){
     Copy-Cell $sh 'L1' ('L'+$row)
     Copy-Cell $sh 'M1' ('M'+$row)
     $sh.Range('L'+$row).Value2=RefLabel $xml ('L'+$row)
     $sh.Range('M'+$row).Formula=RefFormula $xml ('M'+$row)
    }
    $fc=$sh.Range('L1:M8').FormatConditions.Add(2,[Type]::Missing,'=$M$16="미사용(현업)"')
    $fc.Font.Color=0x80726B
    $fc.Interior.Color=0xE0E0E0
   }
  }
 }finally{$zip.Dispose()}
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
 $wb=$xl.Workbooks.Open($tmp)
 Initialize-V33Native $wb $src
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
 $wb=$xl.Workbooks.Open($test)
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
    } else { Near $sh.Range('M1').Value2 177 'nonfield quarter enabled' }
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
 $wb=$xl.Workbooks.Open($test)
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
