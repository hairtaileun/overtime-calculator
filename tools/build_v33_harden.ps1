#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
$expected='45588c9dbb589cd8d27906022c0440e796f9fd6a7c8594e4a6c7e5d553c92b33'
if((Get-FileHash -LiteralPath $src).Hash -ine $expected){throw 'Source digest mismatch'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'};Copy-Item -LiteralPath $src -Destination $dst
function DelProc($mod,[string]$p){$st=$mod.ProcStartLine($p,0);$ct=$mod.ProcCountLines($p,0);$mod.DeleteLines($st,$ct)}
function Last([int]$m){if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}}
$xl=$null;$wb=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false;$xl.Calculation=-4135
 $cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량');$jan=$wb.Worksheets.Item('1월')
 # Bounded names are fixed physical row ranges, even if an individual cell is cut.
 for($m=1;$m -le 12;$m++){
  $last=Last $m
  foreach($c in 'A','B','C','D','E','J','K'){
   # Build literal dollar signs without interpolation ambiguity.
   $ref="'"+$m+"월'!"+'$'+$c+':$'+$c
   $f="=INDEX($ref,2):INDEX($ref,$last)"
   $wb.Names.Add("V33M$m$c",$f)|Out-Null
  }
 }
 $mod=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 foreach($p in 'V33Text','V33Same','V33NameValid','V33CaptureVendors','V33CaptureMonths','V33CaptureMonth','V33CaptureSettings','V33InputError','V33NumericValue','V33Minute','V33Blank','V33NumberRange','V33CheckSettings','V33CheckMonth','Workbook_SheetChange','V33UpdateVendors','V33RestoreLedger'){DelProc $mod $p}
 $mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_harden_events.bas')))
 $component=$wb.VBProject.VBComponents.Add(1);$component.Name='V33Hardening'
 $component.CodeModule.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_harden.bas')))
 # Change only canonical reference construction; leave existing reset and business arithmetic in place.
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $st=$mod.ProcStartLine('V33SetLedgerFormula',0);$ct=$mod.ProcCountLines('V33SetLedgerFormula',0);$matched=$false;$guarded=$false;$whole=$false
 for($r=$st;$r -lt $st+$ct;$r++){
  $line=[string]$mod.Lines($r,1)
  if($line.Trim().StartsWith('j = ref &')){$mod.ReplaceLine($r,'        j = "V33M" & m & "J": k = "V33M" & m & "K": dt = "V33M" & m & "A"');$matched=$true}
  if($line.Trim().StartsWith('guard = ') -and $line.Contains('>=0)')){$mod.ReplaceLine($r,$line.Replace('& ">=0)"','& ">=0)*(INT(" & k & ")=" & k & ")"'));$guarded=$true}
 }
 if(-not($matched -and $guarded)){throw "Missing canonical ledger reference hook: $matched $guarded"}
 # Apply fixed references to every fresh calendar generation.
 $st=$mod.ProcStartLine('V33RestoreMonth',0);$ct=$mod.ProcCountLines('V33RestoreMonth',0);$end=0
 for($r=$st+$ct-1;$r -ge $st;$r--){if(([string]$mod.Lines($r,1)).Trim() -eq 'End Sub'){$end=$r;break}}
 if(-not $end){throw 'Missing canonical month restore'}
 $mod.InsertLines($end,'    V33AnchorMonth sh, m, lastRow')
 # Keep the built-in guide concise and aligned with the supported fixed calendar.
 $cfg.Range('E20').Value2='각 월 C/D열에는 HH:MM 값을 직접 입력합니다. 초 및 자정 경과 근무는 허용하지 않습니다. 다른 파일에서 가져올 때는 값 붙여넣기를 권장합니다.'
 $cfg.Range('E28').Value2='급량 시트에 사용처와 이월금·월별 신청금액을 입력합니다. 사용처는 직접 입력하고 금액은 0 이상의 정수 원 단위로 입력합니다. 각 월 J열 사용처를 먼저 선택하고 K열에 금액을 입력합니다. 잔여금은 급량 P열에서 확인합니다.'
 $cfg.Range('E28:K28').RowHeight=52
 $cfg.Range('E31').Value2='월별 시트는 고정 달력입니다. 날짜 정렬, 행 삽입·삭제 및 셀 밀어넣기/삭제를 하지 않습니다. 입력 오류는 즉시 안내하며 매크로를 허용해야 복원·재생성이 작동합니다. 급량 표 전체 정렬은 가능합니다.'
 $cfg.Range('E31:K31').RowHeight=52
 $wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true;$wb=$xl.Workbooks.Open($dst);$cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량')
 # Real native regeneration exercises the new code, including all twelve months and ledger formulas.
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null
 $xl.EnableEvents=$false
 for($m=1;$m -le 12;$m++){
  $s=$wb.Worksheets.Item("$($m)월");if($s.AutoFilterMode){$s.AutoFilterMode=$false}
  $xl.Run("'$($wb.Name)'!V33MonthPresentation",$s,(Last $m))|Out-Null
  $s.Activate();$s.Range('C2').Select()
 }
 $xl.Run("'$($wb.Name)'!V33LedgerPresentation",$led,$led.ListObjects.Item('V33Ledger').Range.Rows.Count)|Out-Null
 $led.Activate();$led.Range('A2').Select()
 $xl.Run("'$($wb.Name)'!V33SettingsPresentation",$cfg)|Out-Null
 $cfg.Activate();$cfg.Range('B1').Select()
 $xl.Calculation=-4105;$xl.CalculateFullRebuild();$xl.EnableEvents=$true
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "HARDEN_SHA256=$((Get-FileHash -LiteralPath $dst).Hash.ToLowerInvariant())"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}