#Requires -Version 7.0
# Independent read-only Excel regression of the exact native release candidate.
# Use only a pinned candidate from the trusted build; never save test input.
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop'
$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=$null;$wb=$null;$security=$null;$checks=0
function Check($ok,[string]$label){
 if(-not $ok){throw "FAIL: $label"}
 $script:checks++
}
function Near($actual,[double]$expected,[string]$label){
 Check (($null -ne $actual) -and ([Math]::Abs([double]$actual-$expected) -lt 1e-7)) $label
}
function Set-Value($sh,[string]$ref,$value){
 # PowerShell COM dispatch caches the assigned variant type by call site.
 if($value -is [string]){$sh.Range($ref).Value2=[string]$value}
 else{$sh.Range($ref).Value2=[double]$value}
}
function Month([int]$m){return $wb.Worksheets.Item($m.ToString()+'월')}
function LastRow([int]$m){if($m -eq 2){return 30};if($m -in 4,6,9,11){return 31};return 32}
function Calc{$xl.CalculateFullRebuild()}
function RestoreRow($sh,[int]$row,$values){
 for($col=1;$col -le 11;$col++){
  $v=$values.GetValue($values.GetLowerBound(0),($values.GetLowerBound(1)+$col-1));$cell=$sh.Cells.Item($row,$col)
  if($null -eq $v -or ($v -is [string] -and $v -eq '')){$cell.ClearContents()}
  elseif($v -is [string]){$cell.Formula2=[string]$v}
  else{$cell.Value2=[double]$v}
 }
}
try{
 $xl=New-Object -ComObject Excel.Application
 $xl.Visible=$false;$xl.DisplayAlerts=$false
 $security=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($path,0,$true)
 $cfg=$wb.Worksheets.Item('설정')
 Check ($wb.Worksheets.Count -eq 14) '14 sheets'
 foreach($a in 'B10','B11'){
  Check ($cfg.Range($a).Value2 -ceq '아니오') "$a default off"
  Check ([string]$cfg.Range($a).Validation.Formula1 -match '예[,;]아니오') "$a yes/no list"
  Check ($cfg.Range($a).Validation.ShowError -and -not $cfg.Range($a).Validation.IgnoreBlank) "$a validation"
 }
 Check ($cfg.Range('A10').Value2 -ceq '급량분기상한적용' -and $cfg.Range('A11').Value2 -ceq '초근분기상한적용') 'independent captions'
 Check ($cfg.Range('B6').Value2 -ceq '예' -and $cfg.Range('A6').Value2 -ceq '휴일근무수당') 'inverted holiday default'
 Near $cfg.Range('B2').Value2 8 'daily cap'
 Near $cfg.Range('B3').Value2 67 'monthly hour cap'
 Near $cfg.Range('B7').Value2 20 'monthly meal cap'
 Near $cfg.Range('B8').Value2 177 'quarter hour cap'
 Near $cfg.Range('B9').Value2 60 'quarter meal cap'
 Near $cfg.Range('B1').Value2 2027 'default year'
 Near $cfg.Range('B15').Value2 2027 'calendar year'
 Near $cfg.Range('B4').Value2 (6/24) 'start time'
 Near $cfg.Range('B5').Value2 (20/24) 'end time'
 Set-Value $cfg 'B5' (23/24);Set-Value $cfg 'B6' '아니오'
 $holidayDates=@('0101','0208','0209','0301','0503','0505','0513','0719','0816','0914','0915','0916','1004','1011','1227')
 $holidays=0
 for($m=1;$m -le 12;$m++){
  $sh=Month $m;$last=LastRow $m
  Check (-not $sh.ProtectContents) "editable sheet $m"
  for($r=2;$r -le $last;$r++){
   if($m -eq 2 -and $r -eq 30){Check (-not $sh.Range('B30').Value2) 'nonleap day blank';continue}
   $dt=[datetime]::new(2027,$m,$r-1)
   $expected=if($dt.DayOfWeek -in 'Saturday','Sunday' -or $dt.ToString('MMdd') -in $holidayDates){$holidays++;'휴일'}else{'평일'}
   Check ($sh.Cells.Item($r,2).Value2 -ceq $expected) "2027 calendar $m/$r"
   foreach($col in 3,4,9,10,11){Check (-not $sh.Cells.Item($r,$col).Value2) "clean input $m/$r/$col"}
  }
 }
 Check ($holidays -eq 119) '119 holidays'
 # Batch inputs and recalc explicitly; change events remain enabled.
 $xl.Calculation=-4135
 for($m=1;$m -le 12;$m++){
  $sh=Month $m;$last=LastRow $m
  Check ($sh.Range('E1').Value2 -eq '제외시간' -and $sh.Range('F1').Value2 -eq '일일초과') "headers $m"
  Check ([string]$sh.Range('B2').Validation.Formula1 -match '평일[,;]휴일') "day list $m"
  Check ([string]$sh.Range('J2').Validation.Formula1 -match 'V33VendorOptions') "shop list $m"
  for($r=2;$r -le $last;$r++){
   Check ($sh.Cells.Item($r,5).Formula -ceq ('=IF($B{0}="평일",TIME(1,0,0),0)' -f $r)) "E formula $m/$r"
  }
  Set-Value $sh 'B2:B26' '평일'
  Set-Value $sh 'C2:C26' (7/24)
  Set-Value $sh 'D2:D26' (20/24)
 }
 foreach($mealOn in '아니오','예'){
  Set-Value $cfg 'B10' $mealOn
  foreach($hoursOn in '아니오','예'){
   Set-Value $cfg 'B11' $hoursOn
   $mode="meal=$mealOn hours=$hoursOn"
   foreach($mealCap in 20,25){
   Set-Value $cfg 'B7' ([double]$mealCap)
   Calc
   for($m=1;$m -le 12;$m++){
    $sh=Month $m;$sum=(LastRow $m)+1;$pos=($m-1)%3
    $hourCap=if($hoursOn -eq '아니오' -or $pos -lt 2){67}else{43}
    $mealAccepted=if($mealOn -eq '아니오' -or $pos -lt 2){$mealCap}else{60-2*$mealCap}
    Near $sh.Range('F2').Value2 (3/24) "$mode $m daily 3h"
    Near $sh.Range('G2').Value2 1 "$mode $m morning meal"
    Near $sh.Range('H2').Value2 1 "$mode $m evening meal"
    Near $sh.Range('F'+$sum).Value2 (75/24) "$mode $m raw hours"
    $capRow=if($m%3 -eq 0){1+8*[int]($hoursOn -eq '예')+8*[int]($mealOn -eq '예')}else{1}
    Near $sh.Range('M'+$capRow).Value2 ($hourCap/24) "$mode $m applied cap"
    Near $sh.Range('M'+($capRow+1)).Value2 ($hourCap/24) "$mode $m accepted hours"
    Near $sh.Range('F'+($sum+2)).Value2 ((75-$hourCap)/24) "$mode $m unrecognized hours"
    Near $sh.Range('H'+$sum).Value2 $mealAccepted "$mode $m accepted meals"
    Near $sh.Range('H'+($sum+2)).Value2 (50-$mealAccepted) "$mode $m rejected meals"
    if($pos -eq 2){
     $mealOffset=if($hoursOn -eq '예'){8}else{0}
     for($r=1;$r -le 18;$r++){Check ([bool]$sh.Range('L'+$r).Value2 -eq ($r -le $capRow+1)) "$mode $m compact label $r"}
     Check ($sh.Range('L'+$capRow).Value2 -eq '월상한시간') 'monthly cap label follows applied sections'
     if($mealOn -eq '예'){
      Near $sh.Range(('M'+($mealOffset+2))).Value2 $mealCap "$mode $m first month meals"
      Near $sh.Range(('M'+($mealOffset+3))).Value2 $mealCap "$mode $m second month meals"
      Near $sh.Range(('M'+($mealOffset+4))).Value2 $mealAccepted "$mode $m third month meals"
      Near $sh.Range(('M'+($mealOffset+5))).Value2 (2*$mealCap+$mealAccepted) "$mode $m quarter meals"
      Check ($sh.Range(('M'+($mealOffset+8))).Value2 -ceq $mealOn) "$mode $m meal status"
      Near $sh.Range(('M'+($mealOffset+1))).Value2 60 "$mode $m meal ceiling"
      Near $sh.Range(('M'+($mealOffset+6))).Value2 0 "$mode $m quarter meal under"
      Near $sh.Range(('M'+($mealOffset+7))).Value2 ([Math]::Max(0,3*$mealCap-60)) "$mode $m quarter-only meal excess"
     }else{
      Check (-not (@(1..18|ForEach-Object{$sh.Range('L'+$_).Value2}) -contains '분기급량합계')) 'disabled meal section absent'
     }
     if($hoursOn -eq '예'){
      Near $sh.Range('M2').Value2 (67/24) "$mode $m month1 recognized hours"
      Near $sh.Range('M3').Value2 (67/24) "$mode $m month2 recognized hours"
      Near $sh.Range('M4').Value2 ($hourCap/24) "$mode $m month3 recognized hours"
      Near $sh.Range('M5').Value2 ((134+$hourCap)/24) "$mode $m quarter recognized hours"
      Check ($sh.Range('M8').Value2 -ceq $hoursOn) "$mode $m hour status"
      Near $sh.Range('M1').Value2 177 "$mode $m quarter hour cap"
      Near $sh.Range('M6').Value2 0 "$mode $m quarter hour under"
      Near $sh.Range('M7').Value2 (24/24) "$mode $m quarter-only hour excess"
     }else{
      Check (-not (@(1..18|ForEach-Object{$sh.Range('L'+$_).Value2}) -contains '분기초근합계')) 'disabled hour section absent'
     }
    }
   }
  }
 }
 }
 # A low first-month and quarter cap prove no raw excess is carried forward.
 Set-Value $cfg 'B10' '예';Set-Value $cfg 'B11' '예';Set-Value $cfg 'B7' 25;Set-Value $cfg 'B9' 40
 $sh=Month 1
 $sh.Range('C7:D26').ClearContents()
 Calc
 Near $sh.Range('H33').Value2 10 'low prior month 10 meals'
 $sh=Month 2;Near $sh.Range('H31').Value2 25 'second month at cap'
 $sh=Month 3;Near $sh.Range('M12').Value2 5 'third month remaining 5'
 Near $sh.Range('M13').Value2 40 'quarter cap 40'
 Near $sh.Range('M15').Value2 20 'quarter-only excess excludes raw monthly excess'
 Near $sh.Range('M5').Value2 (149/24) 'low first month hours do not exhaust quarter'
 Near $sh.Range('M6').Value2 (28/24) 'low first month quarter hours under'
 Near $sh.Range('M7').Value2 0 'low first month quarter hours excess'
 # Toggle both directions independently with populated months and reduced cap.
 Set-Value $cfg 'B11' '아니오';Calc
 Near $sh.Range('M5').Value2 40 'meal cap retained while overtime cap disabled'
 Check ($sh.Range('L5').Value2 -eq '분기급량합계') 'only meal summary moved to top'
 Set-Value $cfg 'B10' '아니오';Calc
 Check (-not $sh.Range('M13').Value2) 'disabled meal quarter presentation blank'
 Set-Value $cfg 'B11' '예';Calc
 Check (-not $sh.Range('M13').Value2) 'hours cap does not show meal block'
 Set-Value $cfg 'B10' '예';Calc
 Near $sh.Range('M13').Value2 40 'meal cap restored'
 # Zero caps must block only the selected type, not the other.
 Set-Value $cfg 'B9' 0;Set-Value $cfg 'B8' 0;Calc
 Near $sh.Range('M13').Value2 0 'zero meal quarter cap'
 Near $sh.Range('M5').Value2 0 'zero overtime quarter cap'
 Set-Value $cfg 'B10' '아니오';Calc
 Check (-not $sh.Range('M13').Value2) 'zero meal cap ignored when off and block blank'
 Near $sh.Range('M5').Value2 0 'zero overtime cap still enforced'
 Set-Value $cfg 'B8' 177;Set-Value $cfg 'B11' '아니오';Set-Value $cfg 'B7' 20
 # Restore configuration for daily boundary cases.
 Set-Value $cfg 'B9' 60;Set-Value $cfg 'B2' 8;Set-Value $cfg 'B6' '아니오'
 $sh=Month 3
 $cases=@(
  @('평일',28740,64800,3600,60,1,0),
  @('평일',28800,64800,3600,0,0,0),
  @('평일',32400,68400,3600,0,0,0),
  @('평일',32400,68460,3600,60,0,1),
  @('휴일',36000,39600,0,3600,0,0),
  @('휴일',36000,39660,0,3660,1,0),
  @('휴일',36000,54000,5400,12600,1,0),
  @('평일',21600,68400,5400,9000,1,0)
 )
 foreach($c in $cases){
  $sh.Range('C2:D2').ClearContents();Set-Value $sh 'B2' $c[0];Set-Value $sh 'C2' ($c[1]/86400);Set-Value $sh 'D2' ($c[2]/86400);Set-Value $sh 'E2' ($c[3]/86400)
  Calc
  Near $sh.Range('F2').Value2 ($c[4]/86400) 'daily seconds boundary'
  Near $sh.Range('G2').Value2 $c[5] 'morning/holiday boundary'
  Near $sh.Range('H2').Value2 $c[6] 'evening boundary'
 }
 Set-Value $cfg 'B6' '예';Set-Value $sh 'B2' '휴일'
 Calc
 Near $sh.Range('F2').Value2 0 'holiday separate duty not overtime'
 $sh.Range('C2:D2').ClearContents();Set-Value $cfg 'B6' '아니오';Set-Value $sh 'C2' (6/24);Set-Value $sh 'D2' (23/24);Set-Value $sh 'E2' 0
 foreach($cap in 4,8,12){Set-Value $cfg 'B2' ([double]$cap);Calc;Near $sh.Range('F2').Value2 ($cap/24) "daily cap $cap"}
 # Bulk changes reset only rows whose B value changed.
 Set-Value $sh 'B2:B3' '평일';Set-Value $sh 'E2:E3' 0.0625
 Set-Value $sh 'B2:B3' '휴일'
 $sh.Range('E2:E3').Calculate()
 foreach($r in 2,3){Check $sh.Cells.Item($r,5).HasFormula "bulk restored row $r";Near $sh.Cells.Item($r,5).Value2 0 "bulk holiday $r"}
 Set-Value $sh 'E2:E3' 0.0625
 Set-Value $sh 'B2:B3' '휴일'
 Near $sh.Range('E2').Value2 0.0625 'same-value bulk preserves manual'
 Near $sh.Range('E3').Value2 0.0625 'same-value bulk preserves manual 2'
 # Original cross-month meal ledger, with real vendor labels.
 $ledger=$wb.Worksheets.Item('급량')
 $a=[string]$ledger.Range('A2').Value2;$b=[string]$ledger.Range('A3').Value2
 Check ($a -and $b -and $a -ne $b) 'existing vendors'
 Set-Value $ledger 'B2' 40000;Set-Value $ledger 'C2' 25000;Set-Value $ledger 'B3' 10000
 $sh=Month 1;Set-Value $sh 'J2' $a;Set-Value $sh 'K2' 10000
 $sh=Month 2;Set-Value $sh 'J2' $a;Set-Value $sh 'K2' 7500
 $sh=Month 3;Set-Value $sh 'J2' $b;Set-Value $sh 'K2' 3000
 Calc
 Near $ledger.Range('O2').Value2 17500 'vendor A usage'
 Near $ledger.Range('P2').Value2 47500 'vendor A balance'
 Near $ledger.Range('O3').Value2 3000 'vendor B usage'
 Near $ledger.Range('P3').Value2 7000 'vendor B balance'
 # Adversarial regression: wrong values must not silently generate pay.
 Set-Value $cfg 'B2' 8;Set-Value $cfg 'B6' '아니오'
 $sh=Month 1
 $saved=$sh.Range('A2:K2').Formula2;$xl.EnableEvents=$false
 $bad=@(@('평일','abc',(20/24),(1/24)),@('평일',(7/24),'abc',(1/24)),@('평일',(7/24),(6/24),(1/24)),@('',(7/24),(20/24),(1/24)),@('평일',(7/24),(20/24),(-1/24)),@('평일',(7/24),(20/24),'abc'),@('평일',-0.1,(20/24),(1/24)),@('평일',(7/24),1.1,(1/24)))
 foreach($c in $bad){
  Set-Value $sh 'B2' $c[0];Set-Value $sh 'C2' $c[1];Set-Value $sh 'D2' $c[2];Set-Value $sh 'E2' $c[3];Calc
  foreach($a in 'F2','G2','H2'){Near $sh.Range($a).Value2 0 "bad attendance $a"}
 }
 RestoreRow $sh 2 $saved;$xl.EnableEvents=$true
 $sh.Range('C2:D2').ClearContents();Set-Value $sh 'B2' '휴일';Set-Value $sh 'E2' 0;Set-Value $cfg 'B2' 4
 foreach($case in @(@(8.5,9.75,1.25),@(17,18.5,1.5))){
  $sh.Range('C2:D2').ClearContents();Set-Value $sh 'C2' ($case[0]/24);Set-Value $sh 'D2' ($case[1]/24);Calc
  Near $sh.Range('F2').Value2 ($case[2]/24) 'holiday no weekday rounding'
  Near $sh.Range('G2').Value2 1 'holiday meal restored'
 }
 $sh=Month 2;$xl.EnableEvents=$false;$saved=$sh.Range('A30:K30').Formula2;$sh.Range('B30').ClearContents();Set-Value $sh 'C30' (7/24);Set-Value $sh 'D30' (20/24);Calc
 foreach($a in 'F30','G30','H30'){Near $sh.Range($a).Value2 0 'nonexistent blank type excluded'}
 Set-Value $sh 'B30' '평일';Calc
 foreach($a in 'F30','G30','H30'){Near $sh.Range($a).Value2 0 'nonexistent date excluded'}
 RestoreRow $sh 30 $saved
 Set-Value $cfg 'B7' 20.5;Calc;Check ($sh.Range('H31').Value2 -eq '설정 오류') 'fractional meal cap rejected'
 Set-Value $cfg 'B7' 20;$cfg.Range('B10').ClearContents();Calc;Check ($sh.Range('H31').Value2 -eq '설정 오류') 'blank meal switch rejected'
 Set-Value $cfg 'B10' '아니오';Set-Value $cfg 'B11' 'typo';Calc;Check ($sh.Range('M2').Value2 -eq '설정 오류') 'invalid hour switch rejected'
 Set-Value $cfg 'B11' '아니오';$xl.EnableEvents=$true
 Set-Value $ledger 'A31' '상호*?';Set-Value $ledger 'A32' '상호ABC'
 $sh=Month 1;Set-Value $sh 'J4' '상호*?';Set-Value $sh 'K4' 2000;Set-Value $sh 'J5' '상호ABC';Set-Value $sh 'K5' 3000;Calc
 Write-Host ("EXTENDED_LEDGER A31="+$ledger.Range('A31').Value2+" A32="+$ledger.Range('A32').Value2+" O31="+$ledger.Range('O31').Value2+" O32="+$ledger.Range('O32').Value2+" table="+$ledger.ListObjects.Item('V33Ledger').Range.Rows.Count+" J4="+$sh.Range('J4').Value2+" K4="+$sh.Range('K4').Value2+" J5="+$sh.Range('J5').Value2+" K5="+$sh.Range('K5').Value2)
 Near $ledger.Range('O31').Value2 2000 'literal wildcard vendor and extended row' 
 Near $ledger.Range('O32').Value2 3000 'other extended vendor'
 Set-Value $ledger 'A33' '상호*?';Calc;Check (-not $ledger.Range('A33').Value2) 'duplicate vendor rejected'
 Set-Value $ledger 'A31' '이름변경';Calc
 Check ($sh.Range('J4').Value2 -eq '이름변경') 'rename follows existing transaction'
 Near $ledger.Range('O31').Value2 2000 'rename retains history'
 $ledger.Range('A31').ClearContents();Calc;Check ($ledger.Range('A31').Value2 -eq '이름변경') 'deletion with history rejected'
 $xl.EnableEvents=$false;Set-Value $sh 'K4' 'abc';Calc;Near $ledger.Range('O31').Value2 0 'invalid amount excluded';Set-Value $sh 'K4' 2000;$xl.EnableEvents=$true
 # Reordering rows must not redirect historical amounts to a different name.
 Set-Value $sh 'K4' 2000
 $tbl=$ledger.ListObjects.Item('V33Ledger')
 $sort=$tbl.Sort
 $sort.SortFields.Clear()
 $sort.SortFields.Add($tbl.ListColumns.Item(1).DataBodyRange,0,1)|Out-Null
 $sort.Header=1;$sort.Apply();Calc
 $row=0
 for($r=2;$r -le $tbl.Range.Rows.Count;$r++){if($ledger.Cells.Item($r,1).Value2 -eq '이름변경'){$row=$r;break}}
 Check ($row -gt 0) 'sorted vendor remains present'
 Near $ledger.Cells.Item($row,15).Value2 2000 'sorted vendor retains money'
 Set-Value $ledger ('A'+$row) '정렬후변경';Calc
 Check ($sh.Range('J4').Value2 -eq '정렬후변경') 'rename after sorting follows history'
 Near $ledger.Cells.Item($row,15).Value2 2000 'rename after sorting retains money'
 # Ensure changed input year cannot reinterpret old dates when events are disabled.
 $xl.EnableEvents=$false
 Set-Value $cfg 'B1' 2028;Calc
 Check ($cfg.Range('B12').Value2 -eq '설정 오류') 'macro-disabled year mismatch blocked'
 Near $cfg.Range('B15').Value2 2027 'generated year unchanged when events disabled'
 Set-Value $cfg 'B1' 2027;$xl.EnableEvents=$true
 # Existing regeneration macro must still work after adding configurable rows.
 $sh=Month 1;Set-Value $sh 'C2' (7/24);Set-Value $sh 'I2' 'retain';$moneyRow=0;for($r=2;$r -le $tbl.Range.Rows.Count;$r++){if($ledger.Cells.Item($r,1).Value2 -eq '정렬후변경'){$moneyRow=$r;break}}
 Check ($moneyRow -gt 0) 'registered vendor for cancel test';$moneyCell='B'+$moneyRow;Set-Value $ledger $moneyCell 1000;Near $ledger.Range($moneyCell).Value2 1000 'pre-cancel amount actually entered'
 $beforeNames=@(for($r=2;$r -le $tbl.Range.Rows.Count;$r++){if($ledger.Cells.Item($r,1).Value2){[string]$ledger.Cells.Item($r,1).Value2}})
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$false)
 Near $cfg.Range('B1').Value2 2027 'cancel retains year'
 Check ($sh.Range('I2').Value2 -eq 'retain') 'cancel retains attendance notes'
 Near $ledger.Range($moneyCell).Value2 1000 'cancel retains money'
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)
 Calc
 $sh=Month 1
 Check ($sh.Range('B2').Value2 -ceq '휴일') 'regeneration 2028 Jan 1 holiday'
 Near $cfg.Range('B15').Value2 2028 'regeneration year updated'
 foreach($a in 'C2','D2','I2','J2','K2'){Check (-not $sh.Range($a).Value2) "reset $a"}
 Check ($sh.Range('E2').HasFormula) 'reset exclusion formula'
 Check (-not $ledger.Range($moneyCell).Value2) 'reset ledger money'
 $afterNames=@(for($r=2;$r -le $tbl.Range.Rows.Count;$r++){if($ledger.Cells.Item($r,1).Value2){[string]$ledger.Cells.Item($r,1).Value2}})
 Write-Host ('RESET_VENDOR_NAMES_BEFORE='+($beforeNames -join '|')+' AFTER='+($afterNames -join '|'))
 Check ($beforeNames.Count -gt 0 -and ($beforeNames -join '|') -ceq ($afterNames -join '|')) 'reset keeps all vendor names and order'
 $sh=Month 2;Check ($sh.Range('B30').Value2 -in '평일','휴일') 'leap day generated'
 Check ($cfg.Range('B10').Value2 -ceq '아니오' -and $cfg.Range('B11').Value2 -ceq '아니오') 'regeneration preserves selectors'
 $wb.Close($false);$wb=$null
 Write-Host "NATIVE_INDEPENDENT_REGRESSION_PASS=$checks"
}catch{
 Write-Host ("NATIVE_REGRESSION_FAILED_AFTER_CHECKS="+$checks)
 Write-Host $_.InvocationInfo.PositionMessage
 Write-Host $_.ScriptStackTrace
 throw
}finally{
 if($null -ne $wb){try{$wb.Close($false)}catch{}}
 if($null -ne $xl){
  if($null -ne $security){try{$xl.AutomationSecurity=$security}catch{}}
  try{$xl.Quit()}catch{}
  [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)
 }
}
if((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ine $ExpectedSha256){throw 'candidate bytes changed during regression'}

