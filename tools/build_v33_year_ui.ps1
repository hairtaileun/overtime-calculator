#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src).Hash -ine 'b4135d588c89c96e30e1ab2783fd775427c4125b7951e9aafcc27068eb4ca23f'){throw 'Source digest mismatch'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'};Copy-Item -LiteralPath $src -Destination $dst
function PatchProc($mod,[string]$p,[scriptblock]$edit){
 $st=$mod.ProcStartLine($p,0);$ct=$mod.ProcCountLines($p,0);$old=[string]$mod.Lines($st,$ct);$new=& $edit $old
 if(!$new -or $new -ceq $old){throw "Missing expected hook: $p"};$mod.DeleteLines($st,$ct);$mod.InsertLines($st,$new)
}
function Repl([string]$s,[string]$a,[string]$b){if(!$s.Contains($a)){throw "Missing hook: $a"};$s.Replace($a,$b)}
$xl=$null;$wb=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false
 $mod=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $events=Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_polish_events.bas')
 $new=[regex]::Match($events,'(?ms)^Private Sub Workbook_SheetChange\(.*?^End Sub').Value
 if(!$new){throw 'event source missing'}
 PatchProc $mod 'Workbook_SheetChange' {param($s)
  if(!$s.Contains('V33RequestReset CLng(y)')){throw 'year event hook mismatch'}
  $new
 }
 $mod=$wb.VBProject.VBComponents.Item('V33Hardening').CodeModule
 $mod.DeleteLines(1,$mod.CountOfLines);$mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_polish.bas')))
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 PatchProc $mod 'RegenerateAllMonthB' {param($s)
  Repl $s '    V33RequestReset V33GeneratedYearValue()' @'
    Dim y As Variant
    y = ThisWorkbook.Worksheets("설정").Range("B1").Value2
    If IsError(y) Or IsEmpty(y) Then GoTo InvalidYear
    If VarType(y) = vbString Or VarType(y) = vbBoolean Or Not IsNumeric(y) Then GoTo InvalidYear
    If y < 1901 Or y > 9998 Or y <> Fix(y) Then GoTo InvalidYear
    V33RequestReset CLng(y)
    Exit Sub
InvalidYear:
    MsgBox "기준년도는 1901~9998 정수로 입력하세요.", vbExclamation, "기준년도 재생성"
'@
 }
 $mod=$wb.VBProject.VBComponents.Item('V33CompactLayout').CodeModule
 PatchProc $mod 'V33RefreshFebruaryGrid' {param($s)
  $s=Repl $s 'A30:H30' 'A30:I30'
  $s=Repl $s 'A1:H' 'A1:I'
  $s=Repl $s '    Next edge' ("    Next edge"+[Environment]::NewLine+"    V33MonthBorders sh, last")
  $s
 }
 PatchProc $mod 'V33StyleCompactSheet' {param($s)
  Repl $s '    V33CompactOutline sh.Range("L" & monthRow & ":M" & (monthRow + 1))' ('    V33CompactOutline sh.Range("L" & monthRow & ":M" & (monthRow + 1))'+[Environment]::NewLine+'    V33MonthRails sh')
 }
 $cfg=$wb.Worksheets.Item('설정')
 $f=[string]$cfg.Range('B12').Formula2
 $cfg.Range('B12').Formula2=Repl $f 'B1=V33GeneratedYear,' ''
 $cfg.Range('G11').Value2='아니오';$cfg.Range('G12').Value2='예'
 $cfg.Range('E17').Value2='B1은 변경할 연도이며 B15는 실제 생성된 연도입니다. B1만 바꾸면 기록은 유지됩니다. 재생성 버튼을 누르고 예를 선택해야 월별 기록·장부 금액 및 비고가 초기화됩니다. 사용처와 상한 설정은 유지됩니다.'
 # Apply exactly the requested extra borders, without altering daily values or formulas.
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item("$($m)월");$last=([datetime]::DaysInMonth(2027,$m)+1)
  foreach($edge in 7,8,9,10,12){$b=$sh.Range("I1:I$last").Borders.Item($edge);$b.LineStyle=1;$b.Weight=2;$b.Color=0}
  $b=$sh.Range('J1:J50').Borders.Item(7);$b.LineStyle=1;$b.Weight=2;$b.Color=0
  $b=$sh.Range('K1:K2').Borders.Item(10);$b.LineStyle=1;$b.Weight=-4138;$b.Color=0
  $b=$sh.Range('K3:K50').Borders.Item(10);$b.LineStyle=1;$b.Weight=2;$b.Color=0
 }
 $xl.CalculateFullRebuild();$wb.Save();$wb.Close($false);$wb=$null
 Write-Host ('YEAR_UI_SHA256='+(Get-FileHash -LiteralPath $dst).Hash.ToLowerInvariant())
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
