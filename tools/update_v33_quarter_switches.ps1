#Requires -Version 7.0
# Native Excel update of the pinned v3.3 release; never modify the source.
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
$dst=[IO.Path]::GetFullPath($Output)
if((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ine '929b23bb2341e206ed2458c4ecc2d0f01f511876a21eb3711820233db460be82'){throw 'unexpected source digest'}
if(Test-Path -LiteralPath $dst){throw 'output exists'}
[IO.Directory]::CreateDirectory((Split-Path -Parent $dst))|Out-Null
Copy-Item -LiteralPath $src -Destination $dst
$xl=$null;$wb=$null;$success=$false
function LastRow([int]$m){if($m -eq 2){return 30};if($m -in 4,6,9,11){return 31};return 32}
function VbaSnapshot($book){
 $d=@{}
 foreach($c in $book.VBProject.VBComponents){$cm=$c.CodeModule;$d[$c.Name]=if($cm.CountOfLines){[string]$cm.Lines(1,$cm.CountOfLines)}else{''}}
 return $d
}
function GrayIfOff($sh,[string]$range,[string]$condition){
 $fc=$sh.Range($range).FormatConditions.Add(2,[Type]::Missing,$condition)
 $fc.Font.Color=0x80726B;$fc.Interior.Color=0xE0E0E0
}
try{
 $xl=New-Object -ComObject Excel.Application
 $xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false
 $wb=$xl.Workbooks.Open($dst)
 $vbaBefore=VbaSnapshot $wb
 $cfg=$wb.Worksheets.Item('설정')
 if($cfg.Range('A10').Value2 -cne '현업여부' -or $cfg.Range('B7').Value2 -ne 25 -or $cfg.Range('A11').Value2 -or $cfg.Range('B11').Value2){throw 'unexpected settings layout'}
 $cfg.Range('A10:B10').Copy($cfg.Range('A11:B11'))
 $cfg.Range('B7').Value2=[double]20
 $cfg.Range('A10').Value2='급량분기상한적용'
 $cfg.Range('A11').Value2='초근분기상한적용'
 foreach($addr in 'B10','B11'){
  $c=$cfg.Range($addr);$c.Validation.Delete()
  $c.Validation.Add(3,1,1,'예,아니오')
  $c.Validation.IgnoreBlank=$false;$c.Validation.InCellDropdown=$true;$c.Validation.ShowError=$true
  $c.Validation.ErrorMessage='예 또는 아니오를 선택하세요.'
  $c.Value2='아니오'
 }
 $cfg.Range('A8').Value2='분기초근상한'
 $cfg.Range('A:A').ColumnWidth=[Math]::Max(24,[double]$cfg.Range('A:A').ColumnWidth)
 $cfg.Range('A10:A11').WrapText=$true
 $notes=[ordered]@{
  E1='설정값은 B1:B11에서만 수정합니다. 오른쪽 예시는 참고용이며 자동 적용되지 않습니다.'
  E9='B7 월급량상한, B8 분기초근상한, B9 분기급량상한, B10 급량·B11 초근 분기상한 적용 여부를 확인합니다.'
  E10='월 급량 25개 및 분기 60개 상한 시행 시 B7을 25, B10을 예로 변경하고 분기급량합계를 참고합니다. 기본 B7은 20, B10·B11은 아니오입니다.'
  E24='초근은 항상 월상한(B3)을 적용합니다. B11이 예이면 분기잔여시간(B8)도 적용합니다. 분기합계는 월인정시간의 합계입니다.'
  E27='급량은 항상 월상한(B7)을 적용합니다. B10이 예이면 분기잔여(B9)도 적용합니다. 월상한 초과분은 분기에 합산하지 않습니다.'
  E28='예: 월 발생 30·28·32개, 월상한 25이면 B10 예(분기 60): 25·25·10개, 아니오: 25·25·25개 인정.'
  E29='4. 월별 인정·미달·초과 및 3·6·9·12월 분기합계를 확인합니다. 분기상한 미적용 시에도 합계는 표시됩니다.'
 }
 foreach($a in $notes.Keys){$c=$cfg.Range($a);if(-not $c.MergeCells){throw "unexpected guide layout $a"};$c.Value2=[string]$notes[$a];$c.MergeArea.WrapText=$true;$c.MergeArea.RowHeight=if($notes[$a].Length -gt 100){75}elseif($notes[$a].Length -gt 75){60}else{45}}
 $mc='MAX(0,VALUE(설정!$B$7))';$qc='MAX(0,VALUE(설정!$B$9))'
 $hc='MAX(0,VALUE(설정!$B$3))/24';$qh='MAX(0,VALUE(설정!$B$8))/24'
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월');$last=LastRow $m;$sum=$last+1
  $first=$m-(($m-1)%3);$meals=@();$hours=@()
  for($p=$first;$p -lt $m;$p++){$meals+=('''{0}월''!$H${1}' -f $p,((LastRow $p)+1));$hours+=('''{0}월''!$M$2' -f $p)}
  $prevMeals=if($meals.Count){'SUM('+($meals -join ',')+')'}else{'0'}
  $prevHours=if($hours.Count){'SUM('+($hours -join ',')+')'}else{'0'}
  $mealCap=('IF(설정!$B$10="예",MIN({0},MAX(0,{1}-{2})),{0})' -f $mc,$qc,$prevMeals)
  $hourCap=('IF(설정!$B$11="예",MIN({0},MAX(0,{1}-{2})),{0})' -f $hc,$qh,$prevHours)
  $rawMeal=('SUM(G2:H{0})' -f $last)
  $sh.Range('H'+$sum).Formula=('=MIN({0},{1})' -f $rawMeal,$mealCap)
  $sh.Range('H'+($sum+1)).Formula=('=MAX(0,{0}-H{1})' -f $mealCap,$sum)
  $sh.Range('H'+($sum+2)).Formula=('=MAX(0,{0}-H{1})' -f $rawMeal,$sum)
  $caprow=if($m%3 -eq 0){17}else{1}
  $sh.Range('M'+$caprow).Formula='='+$hourCap
  if($m%3 -eq 0){
   $sh.Range('L1:M8').FormatConditions.Delete()
   $sh.Range('L16:M16').Copy($sh.Range('L8:M8'))
   $sh.Range('L8').Value2='초근분기상한적용';$sh.Range('M8').Formula='=설정!$B$11'
   $sh.Range('L16').Value2='급량분기상한적용';$sh.Range('M16').Formula='=설정!$B$10'
   $sh.Range('L:L').ColumnWidth=[Math]::Max(24,[double]$sh.Range('L:L').ColumnWidth)
   $sh.Range('M1').Formula='=IF(설정!$B$11="예",MAX(0,VALUE(설정!$B$8)),"")'
   $sh.Range('M9').Formula='=IF(설정!$B$10="예",MAX(0,VALUE(설정!$B$9)),"")'
   $rawHours=@();$rawMeals=@()
   for($p=$first;$p -le $m;$p++){
    $idx=$p-$first;$pl=LastRow $p;$ps=$pl+1
    $hr=if($p%3 -eq 0){18}else{2}
    $sh.Range('M'+(2+$idx)).Formula=('=''{0}월''!$M${1}' -f $p,$hr)
    $rawHours+=('MIN(MAX(0,''{0}월''!$F${1}),{2})' -f $p,$ps,$hc)
    $rawMeals+=('MIN(SUM(''{0}월''!$G$2:$H${1}),{2})' -f $p,$pl,$mc)
   }
   $sh.Range('L5').Value2='분기초근합계';$sh.Range('M5').Formula='=SUM(M2:M4)'
   $sh.Range('M6').Formula='=IF(설정!$B$11="예",MAX(0,M1/24-M5),"")'
   $sh.Range('M7').Formula=('=IF(설정!$B$11="예",MAX(0,SUM({0})-M1/24),"")' -f ($rawHours -join ','))
   $sh.Range('M14').Formula='=IF(설정!$B$10="예",MAX(0,M9-M13),"")'
   $sh.Range('M15').Formula=('=IF(설정!$B$10="예",MAX(0,SUM({0})-M9),"")' -f ($rawMeals -join ','))
   GrayIfOff $sh 'L1:M1' '=$M$8="아니오"';GrayIfOff $sh 'L6:M7' '=$M$8="아니오"'
   GrayIfOff $sh 'L9:M9' '=$M$16="아니오"';GrayIfOff $sh 'L14:M15' '=$M$16="아니오"'
  }
 }
 $xl.CalculateFullRebuild();$wb.Save();$wb.Close($false);$wb=$null
 $wb=$xl.Workbooks.Open($dst,0,$true)
 $cfg=$wb.Worksheets.Item('설정');$after=VbaSnapshot $wb
 if($after.Count -ne $vbaBefore.Count){throw 'VBA component count changed'}
 foreach($k in $vbaBefore.Keys){if(-not $after.ContainsKey($k) -or $after[$k] -cne $vbaBefore[$k]){throw "VBA source changed $k"}}
 if($cfg.Range('B7').Value2 -ne 20 -or $cfg.Range('B10').Value2 -cne '아니오' -or $cfg.Range('B11').Value2 -cne '아니오'){throw 'reopened defaults mismatch'}
 $wb.Close($false);$wb=$null;$success=$true
 Write-Host 'QUARTER_SWITCH_NATIVE_REOPEN_VBA_PASS'
}finally{
 if($wb){try{$wb.Close($false)}catch{}}
 if($xl){try{$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
 if(-not $success -and (Test-Path -LiteralPath $dst)){Remove-Item -LiteralPath $dst -Force}
}
