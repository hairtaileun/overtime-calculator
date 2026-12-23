#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop'
$p=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$copy=Join-Path (Split-Path $p) ('year-ui-test-'+[guid]::NewGuid()+'.xlsm');Copy-Item -LiteralPath $p -Destination $copy
$xl=$null;$wb=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Val($s,$a){$s.Range($a).Value2}
function SetV($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function Near($a,$b,[string]$label){Check ([math]::Abs([double]$a-[double]$b) -lt 1e-8) "$label ($a / $b)"}
function Border($s,$a,$edge,[bool]$on,[int]$weight=2){$b=$s.Range($a).Borders.Item($edge);if($on){Check ($b.LineStyle -eq 1 -and $b.Weight -eq $weight -and $b.Color -eq 0) "$($s.Name) $a edge $edge actual=$($b.LineStyle)/$($b.Weight)/$($b.Color) expected weight=$weight"}else{Check ($b.LineStyle -eq -4142) "$($s.Name) $a empty edge $edge"}}
function Grids([int]$y){
 for($m=1;$m -le 12;$m++){
  $s=$wb.Worksheets.Item("$($m)월");$last=[datetime]::DaysInMonth($y,$m)+1
  for($r=1;$r -le $last;$r++){foreach($b in 7,8,9,10){Border $s "I$r" $b $true}}
  $active=2;if($m%3 -eq 0){if((Val $cfg 'B10') -eq '예'){$active+=7};if((Val $cfg 'B11') -eq '예'){$active+=7}}
  for($r=1;$r -le 50;$r++){Border $s "J$r" 7 $true;Border $s "K$r" 10 $true $(if($r -le $active){-4138}else{2})}
  foreach($r in 44,50){foreach($b in 8,9){Border $s "J$r" $b $false;Border $s "K$r" $b $false}}
  foreach($r in 51,100,1048576){Border $s "J$r" 7 $false;Border $s "K$r" 10 $false}
 }
}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($copy,0,$false);$cfg=$wb.Worksheets.Item('설정');$s=$wb.Worksheets.Item('1월');$led=$wb.Worksheets.Item('급량')
 Check ($xl.EnableEvents) 'events enabled';Check ($wb.Saved) 'open clean';Check ((Val $cfg 'G11') -eq '아니오' -and (Val $cfg 'G12') -eq '예') 'general switches'
 Grids 2027
 SetV $s 'B2' '평일';SetV $s 'C2' (6/24);SetV $s 'D2' (20/24);SetV $s 'I2' '기록 유지'
 $xl.CalculateFullRebuild();$before=Val $s 'F2';$date=Val $s 'A2';Check ($before -gt 0) 'nonzero calculation'
 $vendor=Val $led 'A2';SetV $s 'J2' $vendor;SetV $s 'K2' 1000;SetV $led 'B2' 7000
 SetV $cfg 'B1' 2028
 $xl.CalculateFullRebuild()
 Near (Val $cfg 'B1') 2028 'requested year changed without dialog';Near (Val $cfg 'B15') 2027 'actual year unchanged';Near (Val $s 'A2') $date 'old dates unchanged';Near (Val $s 'F2') $before 'old calculations unaffected';Near (Val $led 'O2') 1000 'ledger calculated during pending change'
 Check ((Val $cfg 'B12') -eq '정상') 'valid pending year';Check ((Val $s 'I2') -eq '기록 유지') 'old note retained';Check $xl.ScreenUpdating 'screen updating restored'
 # Cancel branch: current candidate year remains entered; generated year and all records remain.
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$false)|Out-Null
 Near (Val $cfg 'B1') 2028 'cancel leaves pending input';Near (Val $cfg 'B15') 2027 'cancel leaves old calendar';Near (Val $led 'B2') 7000 'cancel preserves ledger'
 $wb.Save();$wb.Close($false);$wb=$xl.Workbooks.Open($copy,0,$false);$cfg=$wb.Worksheets.Item('설정');$s=$wb.Worksheets.Item('1월');$led=$wb.Worksheets.Item('급량')
 Near (Val $cfg 'B1') 2028 'pending year persisted';Near (Val $cfg 'B15') 2027 'old calendar persisted';Near (Val $s 'F2') $before 'old computation after reopening'
 # Preset paste (including a different year) is allowed without destructive action.
 $cfg.Activate();$cfg.Range('G2:G12').Copy();$cfg.Range('B1:B11').PasteSpecial(-4163);$xl.CutCopyMode=0
 Near (Val $cfg 'B1') 2027 'paste changed requested year';Check ((Val $cfg 'B10') -eq '아니오' -and (Val $cfg 'B11') -eq '예') 'general switches pasted';Check ((Val $s 'I2') -eq '기록 유지') 'paste retains old records'
 SetV $cfg 'B1' 2028
 # Verify that the button route uses the pending year, and exercise its approval handler.
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $proc=[string]$mod.Lines($mod.ProcStartLine('RegenerateAllMonthB',0),$mod.ProcCountLines('RegenerateAllMonthB',0))
 Check ($proc.Contains('Range("B1").Value2') -and $proc.Contains('V33RequestReset CLng(y)')) 'button reads requested year'
 Check ($cfg.Shapes.Item('btnRegenerate').OnAction -match 'RegenerateAllMonthB') 'button assigned'
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;$xl.CalculateFullRebuild()
 Near (Val $cfg 'B15') 2028 'approved generated new year';Check ($null -eq (Val $s 'I2')) 'approved clears note';Check ($null -eq (Val $led 'B2')) 'approved clears ledger';Check ((Val ($wb.Worksheets.Item('2월')) 'A30') -gt 0) 'leap day present'
 Grids 2028
 # Excel may automatically enable screen updating when a top-level event finishes. Check the user-visible normal state and input results.
 SetV $s 'B2' '평일';$xl.ScreenUpdating=$false;Check (-not $xl.ScreenUpdating) 'screen updating can be disabled';SetV $s 'C2' (6/24);Write-Host "SCREEN_AFTER_TOP_LEVEL_EVENT=$($xl.ScreenUpdating)";Near (Val $s 'C2') (6/24) 'input retained';$xl.ScreenUpdating=$true;SetV $s 'D2' (20/24);Check $xl.ScreenUpdating 'normal screen updating restored';$xl.CalculateFullRebuild();Check ((Val $s 'F2') -gt 0) 'input still works';Border $s 'I2' 7 $true;Border $s 'J50' 7 $true;Border $s 'K50' 10 $true
 SetV $cfg 'B1' 2027;$xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null;$xl.CalculateFullRebuild();Grids 2027
 Check ($null -eq (Val ($wb.Worksheets.Item('2월')) 'A30')) 'nonleap date blank'
 Write-Host "V33_YEAR_UI_PASS=$checks"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)};Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue}
