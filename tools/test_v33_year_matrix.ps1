#Requires -Version 7.0
# Independent minute-level integer model. Read-only Excel COM, never save test data.
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=$null;$wb=$null;$checks=0;$scenarios=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Near($actual,[double]$expected,[string]$label){Check (($null -ne $actual) -and ($actual -is [double] -or $actual -is [int]) -and [Math]::Abs([double]$actual-$expected) -lt 0.0000001) "$label expected=$expected actual=$actual"}
function SetV($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function SetMatrix($range,$values){
 $range.GetType().InvokeMember('Value2',[Reflection.BindingFlags]::SetProperty,$null,$range,[object[]](,$values))|Out-Null
}
function LastRow([int]$m){if($m -eq 2){return 30};if($m -in 4,6,9,11){return 31};return 32}
function MatrixAt($arr,[int]$r,[int]$c){return $arr.GetValue(($arr.GetLowerBound(0)+$r),($arr.GetLowerBound(1)+$c))}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($path,0,$true);$cfg=$wb.Worksheets.Item('설정');$xl.EnableEvents=$false;$xl.Calculation=-4135;Near $cfg.Range('B4').Value2 (4/24) 'new default start'
 $spec=@{};$rng=[Random]::new(20271222)
 $holidayDates=@('0101','0208','0209','0301','0503','0505','0513','0719','0816','0914','0915','0916','1004','1011','1227')
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월');$days=[DateTime]::DaysInMonth(2027,$m)
  for($d=1;$d -le $days;$d++){
   $date=[DateTime]::new(2027,$m,$d)
   $holiday=($date.DayOfWeek -in 'Saturday','Sunday' -or $date.ToString('MMdd') -in $holidayDates)
   $a=@(0,239,240,241,300,359,360,420,479,480,510,539,540,600,960,1080,1140,1200)[$rng.Next(18)]
   $b=@(0,60,600,1020,1080,1081,1140,1141,1200,1320,1380,1439)[$rng.Next(12)]
   if($b -le $a){$b=[Math]::Min(1439,$a+1+$rng.Next(1,1440-$a-1))}
   $e=if($holiday){@(0,0,30,60,90)[$rng.Next(5)]}else{@(0,30,60,60,90,120)[$rng.Next(6)]}
   $mode=($d+$m)%11
   if($mode -eq 0){$a=$null;$b=$null}elseif($mode -eq 1){$b=$null}elseif($mode -eq 2){$a=$null}
   $rr=$d+1
   if($null -eq $a){$sh.Range('C'+$rr).ClearContents()}else{SetV $sh ('C'+$rr) ([double]$a/1440)}
   if($null -eq $b){$sh.Range('D'+$rr).ClearContents()}else{SetV $sh ('D'+$rr) ([double]$b/1440)}
   SetV $sh ('E'+$rr) ([double]$e/1440)
   foreach($pair in @(@('C',$a),@('D',$b),@('E',$e))){$got=$sh.Range($pair[0]+$rr).Value2;if($null -eq $pair[1]){Check ($null -eq $got) 'fixture blank'}else{Near $got ($pair[1]/1440) 'fixture scalar minutes'}}
   $spec["$m-$d"]=@{holiday=$holiday;a=$a;b=$b;e=$e}
  }
 }
 foreach($field in '아니오','예'){foreach($endLimit in 1200,1380){foreach($cap in 4,8){foreach($duty in '아니오','예'){foreach($hourOn in '아니오','예'){foreach($mealOn in '아니오','예'){
  $scenarios++;$mealCap=if($cap -eq 4){25}else{20}
  SetV $cfg 'B12' $field;SetV $cfg 'B5' ($endLimit/1440);SetV $cfg 'B2' $cap;SetV $cfg 'B6' $duty;SetV $cfg 'B7' $mealCap;SetV $cfg 'B10' $mealOn;SetV $cfg 'B11' $hourOn
  $xl.CalculateFullRebuild();$qh=0;$qm=0;$qEventH=0;$qEventM=0
  for($m=1;$m -le 12;$m++){
   $sh=$wb.Worksheets.Item($m.ToString()+'월');$last=LastRow $m;$sum=$last+1;$days=[DateTime]::DaysInMonth(2027,$m);$vals=$sh.Range('F2:H'+($days+1)).Value2
   $rawH=0;$rawM=0;$rawDuty=0
   for($d=1;$d -le $days;$d++){
    $x=$spec["$m-$d"];$a=$x.a;$b=$x.b;$e=$x.e;$f=0;$g=0;$h=0
    if($null -ne $a -and $null -ne $b){
     if($x.holiday){
      if($duty -eq '아니오'){$net=[Math]::Max(0,[Math]::Min($b,$endLimit)-[Math]::Max($a,240)-$e);if($field -eq '예' -or $net -ge 60){$f=[Math]::Min($cap*60,$net)}}
     }else{
      if($field -eq '아니오'){
       $mor=[Math]::Max(0,[Math]::Min([Math]::Min($b,$endLimit),540)-[Math]::Max($a,240))
       $aft=[Math]::Max(0,[Math]::Min($b,$endLimit)-[Math]::Max([Math]::Max($a,240),1080))
       $gross=if($mor -ge 60){$mor+$aft}elseif($aft -ge 60){$aft}else{0}
       $f=[Math]::Min($cap*60,[Math]::Max(0,$gross-$e))
      }else{$f=[Math]::Min($cap*60,[Math]::Max(0,[Math]::Min($b,$endLimit)-[Math]::Max($a,240)-540-$e))}
     }
    }
    if($x.holiday){
     if($duty -eq '아니오' -and $null -ne $a -and $null -ne $b -and ([Math]::Min($b,$endLimit)-[Math]::Max($a,240)-$e) -ge 60){$g=1}
     if($duty -eq '예' -and $null -ne $a -and $null -ne $b -and $a -le 540 -and $b -ge 1080){$rawDuty++}
    }else{
     if($null -ne $a -and $a -le 480){$g=1}
     if($null -ne $b -and $b -ge 1140){$h=1}
    }
    if([Math]::Abs([double](MatrixAt $vals ($d-1) 0)-($f/1440)) -gt 0.0000001){
     $rr=$d+1
     Write-Host ("MATRIX_DIAGNOSTIC cap="+$cfg.Range('B2').Value2+" duty="+$cfg.Range('B6').Value2+" status="+$cfg.Range('B13').Value2+" date="+$sh.Range('A'+$rr).Value2+" B="+$sh.Range('B'+$rr).Value2+" C="+$sh.Range('C'+$rr).Value2+" D="+$sh.Range('D'+$rr).Value2+" E="+$sh.Range('E'+$rr).Value2+" a=$a b=$b e=$e holiday="+$x.holiday)
     Write-Host ("MATRIX_FORMULA "+$sh.Range('F'+$rr).Formula2)
    }
    Near (MatrixAt $vals ($d-1) 0) ($f/1440) "scenario $scenarios month $m day $d hours"
    Near (MatrixAt $vals ($d-1) 1) $g "scenario $scenarios month $m day $d morning"
    Near (MatrixAt $vals ($d-1) 2) $h "scenario $scenarios month $m day $d evening"
    $rawH+=$f;$rawM+=$g+$h
   }
   if($field -eq '아니오'){$rawH+=600}
   $limH=67*60;if($hourOn -eq '예'){$limH=[Math]::Min($limH,[Math]::Max(0,177*60-$qh))}
   $limM=$mealCap;if($mealOn -eq '예'){$limM=[Math]::Min($limM,[Math]::Max(0,60-$qm))}
   $acH=[Math]::Min($rawH,$limH);$acM=[Math]::Min($rawM,$limM);$qh+=$acH;$qm+=$acM;$qEventH+=[Math]::Min($rawH,67*60);$qEventM+=[Math]::Min($rawM,$mealCap)
   $mr=if($m%3 -eq 0){1+7*[int]($hourOn -eq '예')+7*[int]($mealOn -eq '예')}else{1}
   Near $sh.Range('F'+$sum).Value2 ($rawH/1440) 'raw monthly hours'
   Near $sh.Range('F'+($sum+1)).Value2 ([Math]::Max(0,$limH-$rawH)/1440) 'monthly hour under'
   Near $sh.Range('F'+($sum+2)).Value2 ([Math]::Max(0,$rawH-$limH)/1440) 'monthly hour over'
   if($duty -eq '예'){Near $sh.Range('F'+($sum+3)).Value2 $rawDuty 'monthly separate duty count'}else{Check ($sh.Range('F'+($sum+3)).Value2 -eq '') 'monthly separate duty hidden'}
   Near $sh.Range('M'+$mr).Value2 ($limH/1440) 'monthly hours limit'
   Near $sh.Range('M'+($mr+1)).Value2 ($acH/1440) 'monthly accepted hours'
   Near $sh.Range('H'+$sum).Value2 $acM 'monthly accepted meal count'
   Near $sh.Range('H'+($sum+1)).Value2 ([Math]::Max(0,$limM-$acM)) 'monthly meal under'
   Near $sh.Range('H'+($sum+2)).Value2 ($rawM-$acM) 'monthly meal over'
   Near $sh.Range('H'+($sum+3)).Value2 $rawM 'monthly raw meal count'
   if($m%3 -eq 0){
    if($hourOn -eq '예'){Near $sh.Range('M5').Value2 ($qh/1440) 'quarter hours';Near $sh.Range('M6').Value2 ([Math]::Max(0,177*60-$qh)/1440) 'quarter hour under';Near $sh.Range('M7').Value2 ([Math]::Max(0,$qEventH-177*60)/1440) 'quarter hour over'}
    else{Check (-not (@(1..18|ForEach-Object{$sh.Range('L'+$_).Value2}) -contains '분기초근합계')) 'quarter hour hidden'}
    if($mealOn -eq '예'){$off=if($hourOn -eq '예'){7}else{0};Near $sh.Range('M'+($off+5)).Value2 $qm 'quarter meals';Near $sh.Range('M'+($off+6)).Value2 ([Math]::Max(0,60-$qm)) 'quarter meal under';Near $sh.Range('M'+($off+7)).Value2 ([Math]::Max(0,$qEventM-60)) 'quarter meal over'}
    else{Check (-not (@(1..18|ForEach-Object{$sh.Range('L'+$_).Value2}) -contains '분기급량합계')) 'quarter meal hidden'}
    for($r=1;$r -le 18;$r++){Check ([bool]$sh.Range('L'+$r).Value2 -eq ($r -le $mr+1)) 'compact daily scenario layout'}
    $qh=0;$qm=0;$qEventH=0;$qEventM=0
   }
  }
  Write-Host "YEAR_MATRIX_SCENARIO_PASS=$scenarios CUMULATIVE=$checks cap=$cap duty=$duty quarterHours=$hourOn quarterMeals=$mealOn end=$endLimit"
 }}}}}}
 Write-Host "V33_YEAR_MATRIX_PASS=$checks SCENARIOS=$scenarios"
 $wb.Close($false);$wb=$null
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'candidate changed'}

