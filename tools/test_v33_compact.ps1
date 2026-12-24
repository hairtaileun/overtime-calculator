#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$p=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=$null;$wb=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Near($actual,[double]$expected,[string]$label){Check (($actual -is [double] -or $actual -is [int]) -and [math]::Abs($actual-$expected) -lt 1e-7) "$label actual=$actual expected=$expected"}
function SetV($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function Calc{$xl.CalculateFullRebuild()}
function Preset($cfg,$col,$expected){
 for($i=0;$i -lt 12;$i++){
  $v=$cfg.Range($col+($i+2)).Value2
  if($expected[$i] -is [string]){Check ($v -ceq $expected[$i]) "preset $col/$i"}else{Near $v $expected[$i] "preset $col/$i"}
 }
}
function PastePreset($cfg,$col,$expected){
 $cfg.Activate();$cfg.Range($col+'2:'+$col+'13').Copy();$cfg.Range('B1:B12').PasteSpecial(-4163);$xl.CutCopyMode=0;Calc
 for($i=0;$i -lt 12;$i++){
  $v=$cfg.Range('B'+($i+1)).Value2
  if($expected[$i] -is [string]){Check ($v -ceq $expected[$i]) "paste preset $col/$i"}else{Near $v $expected[$i] "paste preset $col/$i"}
  Check $cfg.Range('B'+($i+1)).Validation.ShowError "validation retained $col/$i"
 }
}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($p,0,$true);$cfg=$wb.Worksheets.Item('설정');$s=$wb.Worksheets.Item('3월')
 $default=@(2027,8,67,(4/24),(20/24),'예',20,177,60,'아니오','아니오','예');$other=@(2027,8,67,(6/24),(23/24),'아니오',20,177,60,'아니오','예','아니오')
 Preset $cfg 'F' $default;Preset $cfg 'G' $other
 foreach($sh in $wb.Worksheets){$sh.Activate();Check $xl.ActiveWindow.DisplayGridlines "$($sh.Name) gridlines";foreach($i in 5,6){Check ($sh.Range('A1').Borders.Item($i).LineStyle -eq -4142) "$($sh.Name) no diagonal $i"};Check (-not $xl.ActiveWindow.FreezePanes) "$($sh.Name) no freeze"}
 for($r=1;$r -le 16;$r++){Check ($cfg.Range('B'+$r).HorizontalAlignment -eq -4108) "setting centered $r"}
 foreach($r in 2,3,8){Check ($cfg.Range('B'+$r).NumberFormat -eq '0') "integer display $r"}
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월');$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  for($r=$last+1;$r -le $last+4;$r++){Check ($sh.Range('E'+$r).HorizontalAlignment -eq -4108) "$m centered summary $r"}
  foreach($r in 51,100,1000,100000,1048576){foreach($col in 'J','K'){foreach($b in 5,6,7,8,9,10){Check ($sh.Range($col+$r).Borders.Item($b).LineStyle -eq -4142) "$m $col$r border $b"}}}
 }
 # Paste both complete presets into B1:B12 in a live workbook, retaining existing entries.
 SetV $s 'I2' 'keep';PastePreset $cfg 'G' $other;Check ($s.Range('I2').Value2 -eq 'keep') 'preset did not reset records'
 PastePreset $cfg 'F' $default
 foreach($h in '아니오','예'){foreach($meal in '아니오','예'){
  SetV $cfg 'B11' $h;SetV $cfg 'B10' $meal;Calc
  $hoursN=if($h -eq '예'){7}else{0};$mealsN=if($meal -eq '예'){7}else{0};$mr=1+$hoursN+$mealsN
  foreach($m in 3,6,9,12){
   $sh=$wb.Worksheets.Item($m.ToString()+'월');$sh.Activate()
   Check ($sh.Range('L'+$mr).Value2 -eq '월상한시간' -and $sh.Range('L'+($mr+1)).Value2 -eq '월인정시간') 'month summary follows applied blocks'
   for($r=1;$r -le 18;$r++){
    $on=$r -le $mr+1;Check ([bool]$sh.Range('L'+$r).Value2 -eq $on) "compact $h $meal $m $r"
    $fmt=$sh.Range('M'+$r).DisplayFormat.NumberFormat
    $shouldTime=($r -in $mr,($mr+1)) -or ($h -eq '예' -and $r -ge 2 -and $r -le 7)
    if($r -ge 17){Check ($fmt -eq 'General' -and $null -eq $sh.Range('M'+$r).Value2 -and -not $sh.Range('M'+$r).HasFormula) 'unused tail truly blank'}
    elseif($shouldTime){Check ($fmt -eq '[h]:mm') "time format $h $meal $m $r $fmt"}
    else{Check ($fmt -eq '0') "count/empty format $h $meal $m $r $fmt"}
    if(-not $on){
     Check (-not $sh.Range('M'+$r).Value2) 'trailing calculation empty'
     Check ($sh.Range('L'+$r).DisplayFormat.Interior.Pattern -eq -4142) 'trailing default fill'
    }
   }
   if($h -eq '예'){Check ($sh.Range('L5').Value2 -eq '분기초근합계') 'hour block first';Near $sh.Range('M1').Value2 177 'hour cap numeric'}
   if($meal -eq '예'){Check ($sh.Range('L'+($hoursN+5)).Value2 -eq '분기급량합계') 'meal block after applied hours';Near $sh.Range('M'+($hoursN+1)).Value2 60 'meal cap numeric'}
  }
 }}
 # Reset while compact layout active, including damaged summary formula and leap calendar; no saved changes.
 SetV $cfg 'B10' '예';SetV $cfg 'B11' '아니오';SetV $s 'M8' 99
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;Calc
 Check ($s.Range('M8').HasFormula -and $s.Range('L8').Value2 -eq '월상한시간') 'compact formulas repaired'
 Near $s.Range('M8').Value2 (67/24) 'restored monthly cap'
 Check ($wb.Worksheets.Item('2월').Range('A30').Value2 -is [double]) 'leap year'
 $wb.Close($false);$wb=$null;Write-Host "V33_COMPACT_PASS=$checks"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate changed'}
