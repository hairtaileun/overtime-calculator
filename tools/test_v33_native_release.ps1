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
try{
 $xl=New-Object -ComObject Excel.Application
 $xl.Visible=$false;$xl.DisplayAlerts=$false
 $security=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($path,0,$true)
 $cfg=$wb.Worksheets.Item('설정')
 Check ($wb.Worksheets.Count -eq 14) '14 sheets'
 Check ($cfg.Range('B10').Value2 -eq '비현업') 'default mode'
 Check ([string]$cfg.Range('B10').Validation.Formula1 -match '현업[,;]비현업') 'mode list'
 Near $cfg.Range('B2').Value2 8 'daily cap'
 Near $cfg.Range('B3').Value2 67 'monthly hour cap'
 Near $cfg.Range('B7').Value2 25 'monthly meal cap'
 Near $cfg.Range('B8').Value2 177 'quarter hour cap'
 Near $cfg.Range('B9').Value2 60 'quarter meal cap'
 # Batch inputs and recalc explicitly; change events remain enabled.
 $xl.Calculation=-4135
 for($m=1;$m -le 12;$m++){
  $sh=Month $m;$last=LastRow $m
  Check ($sh.Range('E1').Value2 -eq '제외시간' -and $sh.Range('F1').Value2 -eq '일일초과') "headers $m"
  Check ([string]$sh.Range('B2').Validation.Formula1 -match '평일[,;]휴일') "day list $m"
  Check ([string]$sh.Range('J2').Validation.Formula1 -match '급량!') "shop list $m"
  for($r=2;$r -le $last;$r++){
   Check ($sh.Cells.Item($r,5).Formula -ceq ('=IF($B{0}="평일",TIME(1,0,0),0)' -f $r)) "E formula $m/$r"
  }
  Set-Value $sh 'B2:B26' '평일'
  Set-Value $sh 'C2:C26' (7/24)
  Set-Value $sh 'D2:D26' (20/24)
 }
 foreach($mode in '현업','비현업'){
  Set-Value $cfg 'B10' $mode
  foreach($mealCap in 20,25){
   Set-Value $cfg 'B7' ([double]$mealCap)
   Calc
   for($m=1;$m -le 12;$m++){
    $sh=Month $m;$sum=(LastRow $m)+1;$pos=($m-1)%3
    $hourCap=if($mode -eq '현업' -or $pos -lt 2){67}else{43}
    $mealAccepted=if($pos -lt 2){$mealCap}else{60-2*$mealCap}
    Near $sh.Range('F2').Value2 (3/24) "$mode $m daily 3h"
    Near $sh.Range('G2').Value2 1 "$mode $m morning meal"
    Near $sh.Range('H2').Value2 1 "$mode $m evening meal"
    Near $sh.Range('F'+$sum).Value2 (75/24) "$mode $m raw hours"
    $capRow=if($m%3 -eq 0){17}else{1}
    Near $sh.Range('M'+$capRow).Value2 ($hourCap/24) "$mode $m applied cap"
    Near $sh.Range('M'+($capRow+1)).Value2 ($hourCap/24) "$mode $m accepted hours"
    Near $sh.Range('F'+($sum+2)).Value2 ((75-$hourCap)/24) "$mode $m unrecognized hours"
    Near $sh.Range('H'+$sum).Value2 $mealAccepted "$mode $m accepted meals"
    Near $sh.Range('H'+($sum+2)).Value2 (50-$mealAccepted) "$mode $m rejected meals"
    if($pos -eq 2){
     Near $sh.Range('M10').Value2 $mealCap "$mode $m first month meals"
     Near $sh.Range('M11').Value2 $mealCap "$mode $m second month meals"
     Near $sh.Range('M12').Value2 (60-2*$mealCap) "$mode $m third month meals"
     Near $sh.Range('M13').Value2 60 "$mode $m quarter meals"
     Near $sh.Range('M15').Value2 (3*$mealCap-60) "$mode $m quarter-only excess"
     if($mode -eq '비현업'){
      Near $sh.Range('M1').Value2 177 "$m quarter cap"
      Near $sh.Range('M2').Value2 (67/24) "$m month1 recognized hours"
      Near $sh.Range('M3').Value2 (67/24) "$m month2 recognized hours"
      Near $sh.Range('M4').Value2 (43/24) "$m month3 recognized hours"
      Near $sh.Range('M5').Value2 (177/24) "$m quarter recognized hours"
     }else{
      Check ([string]::IsNullOrEmpty([string]$sh.Range('M5').Value2)) "$m field quarter blank"
     }
    }
   }
  }
 }
 # A low first-month and quarter cap prove no raw excess is carried forward.
 Set-Value $cfg 'B10' '비현업';Set-Value $cfg 'B7' 25;Set-Value $cfg 'B9' 40
 $sh=Month 1
 $sh.Range('C7:D26').ClearContents()
 Calc
 Near $sh.Range('H33').Value2 10 'low prior month 10 meals'
 $sh=Month 2;Near $sh.Range('H31').Value2 25 'second month at cap'
 $sh=Month 3;Near $sh.Range('M12').Value2 5 'third month remaining 5'
 Near $sh.Range('M13').Value2 40 'quarter cap 40'
 Near $sh.Range('M15').Value2 20 'quarter-only excess excludes raw monthly excess'
 # Restore configuration for daily boundary cases.
 Set-Value $cfg 'B9' 60;Set-Value $cfg 'B2' 8;Set-Value $cfg 'B6' '예'
 $sh=Month 3
 $cases=@(
  @('평일',28799,64800,3600,1,1,0),
  @('평일',28800,64800,3600,0,0,0),
  @('평일',32400,68459,3600,59,0,0),
  @('평일',32400,68460,3600,60,0,1),
  @('휴일',36000,39659,0,3659,0,0),
  @('휴일',36000,39660,0,3660,1,0),
  @('휴일',36000,54000,5400,12600,1,0),
  @('평일',21600,68400,5400,9000,1,0)
 )
 foreach($c in $cases){
  Set-Value $sh 'B2' $c[0];Set-Value $sh 'C2' ($c[1]/86400);Set-Value $sh 'D2' ($c[2]/86400);Set-Value $sh 'E2' ($c[3]/86400)
  $sh.Range('F2:H2').Calculate()
  Near $sh.Range('F2').Value2 ($c[4]/86400) 'daily seconds boundary'
  Near $sh.Range('G2').Value2 $c[5] 'morning/holiday boundary'
  Near $sh.Range('H2').Value2 $c[6] 'evening boundary'
 }
 Set-Value $cfg 'B6' '아니오';Set-Value $sh 'B2' '휴일'
 $sh.Range('F2:H2').Calculate()
 Near $sh.Range('F2').Value2 0 'holiday separate duty not overtime'
 Set-Value $cfg 'B6' '예';Set-Value $sh 'C2' (6/24);Set-Value $sh 'D2' (23/24);Set-Value $sh 'E2' 0
 foreach($cap in 4,8,12){Set-Value $cfg 'B2' ([double]$cap);$sh.Range('F2:H2').Calculate();Near $sh.Range('F2').Value2 ($cap/24) "daily cap $cap"}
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
