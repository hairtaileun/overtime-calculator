#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src).Hash -ine 'dbb16b6d9ee13e4a4e51c62721b09792e21892e4cd561021fc643dbe7460cd88'){throw 'Source digest mismatch'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'};Copy-Item -LiteralPath $src -Destination $dst
function DelProc($mod,[string]$p){$st=$mod.ProcStartLine($p,0);$ct=$mod.ProcCountLines($p,0);$mod.DeleteLines($st,$ct)}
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
 Write-Host ('ORIGINAL_OPEN='+$mod.Lines($mod.ProcStartLine('Workbook_Open',0),$mod.ProcCountLines('Workbook_Open',0)))
 foreach($p in 'V33Text','V33Same','V33NameValid','V33CaptureVendors','V33CaptureMonths','V33CaptureMonth','V33CaptureSettings','V33InputError','V33NumericValue','V33Minute','V33Blank','V33NumberRange','V33CheckSettings','V33CheckMonth','Workbook_SheetChange','V33CheckFixedCalendar','Workbook_BeforeSave','Workbook_SheetSelectionChange','V33UpdateVendors','V33RestoreLedger'){DelProc $mod $p}
 $mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_polish_events.bas')))
 PatchProc $mod 'Workbook_Open' {param($s)
  $s=Repl $s '    V33FormatCompactSummaries' '    '' Summary layout is persisted; settings changes and regeneration refresh it.'
  $s=Repl $s '    SetupRegenerateButton' ('    Dim btn As Shape' + [Environment]::NewLine + '    On Error Resume Next' + [Environment]::NewLine + '    Set btn = Me.Worksheets("설정").Shapes("btnRegenerate")' + [Environment]::NewLine + '    On Error GoTo 0' + [Environment]::NewLine + '    If btn Is Nothing Then SetupRegenerateButton')
  $s
 }
 $mod=$wb.VBProject.VBComponents.Item('V33Hardening').CodeModule
 $mod.DeleteLines(1,$mod.CountOfLines);$mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_polish.bas')))
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 PatchProc $mod 'V33ApplyReset' {param($s)
  $s=Repl $s 'snapshots(m) = sh.Range("A1:M" & (lastRow + 4)).Formula2' 'snapshots(m) = V33TypedSnapshot(sh.Range("A1:M" & (lastRow + 4)))'
  $s=Repl $s 'ledgerSnapshot = led.Range("A2:Q" & ledgerLast).Formula2' 'ledgerSnapshot = V33TypedSnapshot(led.Range("A2:Q" & ledgerLast))'
  $s
 }
 $mod=$wb.VBProject.VBComponents.Item('V33CompactLayout').CodeModule
 PatchProc $mod 'V33CompactRestore' {param($s)
  $s=Repl $s 'For r = 1 To 18' 'For r = 1 To 16'
  $s=Repl $s '    V33StyleCompactSheet sh' ('    sh.Range("L17:M18").ClearContents' + [Environment]::NewLine + '    sh.Range("L17:M18").ClearFormats' + [Environment]::NewLine + '    V33StyleCompactSheet sh')
  $s
 }
 PatchProc $mod 'V33StyleCompactSheet' {param($s) Repl $s '        last = 18' '        last = 16'}
 PatchProc $mod 'V33RefreshFebruaryGrid' {param($s)
  $s=Repl $s '    sh.Range("A30:H30").Borders.LineStyle = xlNone' ('    V33MonthPresentation sh, 30' + [Environment]::NewLine + '    sh.Range("A30:H30").Borders.LineStyle = xlNone')
  $s
 }
 # Only obsolete cells outside the working blocks, not the user's calculation formulas.
 foreach($m in 3,6,9,12){$s=$wb.Worksheets.Item("$($m)월");$s.Range('L17:M18').ClearContents();$s.Range('L17:M18').ClearFormats()}
 $wb.Worksheets.Item('1월').Range('Q3').ClearFormats()
 $wb.Worksheets.Item('8월').Range('P12').ClearFormats()
 $cfg=$wb.Worksheets.Item('설정')
 # Existing instructions already say fixed dates and value paste; clarify only actual supported operations.
 $cfg.Range('E31').Value2='월별 시트는 고정 달력입니다. 날짜 정렬, 행 삽입·삭제, 잘라내기 및 계산 수식 변경은 하지 않습니다. 입력 오류는 즉시 안내합니다. 급량 표 전체 정렬은 가능합니다.'
 $wb.ForceFullCalculation=$false
 $xl.CalculateFullRebuild();$wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true;$wb=$xl.Workbooks.Open($dst,0,$false)
 Write-Host ('OPEN_SAVED_BEFORE='+$wb.Saved)
 $xl.EnableEvents=$false
 $xl.Run("'$($wb.Name)'!V33RefreshFebruaryGrid")|Out-Null
 $xl.CalculateFullRebuild()
 $wb.Worksheets.Item('설정').Activate();$wb.Worksheets.Item('설정').Range('B1').Select()
 $xl.EnableEvents=$true
 $wb.Save();$wb.Close($false);$wb=$null
 # Check cold reopen without writing a cell or recalculating explicitly.
 $wb=$xl.Workbooks.Open($dst,0,$false);Write-Host ('OPEN_SAVED_AFTER='+$wb.Saved)
 $btn=$wb.Worksheets.Item('설정').Shapes.Item('btnRegenerate')
 Write-Host ('REGENERATE_ACTION='+$btn.OnAction)
 if([string]$btn.OnAction -notmatch 'RegenerateAllMonthB'){throw 'Regeneration button binding missing'}
 $wb.Close($false);$wb=$null
 $xl.EnableEvents=$false;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst,0,$false);Write-Host ('OPEN_SAVED_WITH_EVENTS_DISABLED='+$wb.Saved)
 $xl.EnableEvents=$true
 $wb.Close($false);$wb=$null
 Write-Host "POLISH_SHA256=$((Get-FileHash -LiteralPath $dst).Hash.ToLowerInvariant())"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}