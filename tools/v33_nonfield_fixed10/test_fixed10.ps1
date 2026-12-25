#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=$null;$wb=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Near($actual,[double]$expected,[string]$label){Check (($null -ne $actual) -and ($actual -is [double] -or $actual -is [int]) -and [Math]::Abs([double]$actual-$expected) -lt 1e-7) "$label expected=$expected actual=$actual"}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($path,0,$true)
 $cfg=$wb.Worksheets.Item('설정');$m1=$wb.Worksheets.Item('1월');$m2=$wb.Worksheets.Item('2월');$m3=$wb.Worksheets.Item('3월')

 # 1. Default field mode (B12=예): empty month has 0:00
 Near $m1.Range('F33').Value2 0 'field empty month raw=0'
 Near $m1.Range('M2').Value2 0 'field empty month accepted=0'
 Near $m1.Range('F34').Value2 (67/24) 'field empty month under=67h'

 # 2. Switch to non-field mode (B12=아니오, B11=예, B4=06:00, B5=23:00, B6=아니오)
 $cfg.Range('B4').Value2=(6/24);$cfg.Range('B5').Value2=(23/24);$cfg.Range('B6').Value2='아니오';$cfg.Range('B11').Value2='예';$cfg.Range('B12').Value2='아니오'
 $xl.CalculateFullRebuild()
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32};$sum=$last+1
  Near $sh.Range("F$sum").Value2 (10/24) "nonfield empty ${m}월 raw=10h"
  Near $sh.Range("F$($sum+1)").Value2 (57/24) "nonfield empty ${m}월 under=57h"
  Near $sh.Range("F$($sum+2)").Value2 0 "nonfield empty ${m}월 over=0"
 }
 Near $m3.Range('M5').Value2 (30/24) 'nonfield empty Q1 sum=30h'
 Near $m3.Range('M6').Value2 (147/24) 'nonfield empty Q1 under=147h'

 # 3. Non-field single day 08:00~18:30 E=01:00 => daily 0:30, monthly 10:30
 $m1.Range('C5').Value2=(8/24);$m1.Range('D5').Value2=(18.5/24)
 $xl.CalculateFullRebuild()
 Near $m1.Range('F5').Value2 (0.5/24) 'nonfield 08:00~18:30 daily=0:30'
 Near $m1.Range('F33').Value2 (10.5/24) 'nonfield 08:00~18:30 monthly raw=10:30'
 Near $m1.Range('M2').Value2 (10.5/24) 'nonfield 08:00~18:30 monthly accepted=10:30'

 # 4. Non-field 57h actual + 10h fixed = 67h in 1월 & 2월, 40h actual + 10h fixed = 50h in 3월 -> 3월 capped at 43h, Q1=177h
 $m1.Range('C5:D5').ClearContents()|Out-Null
 # 1월: 14 weekdays x 4h + 1 weekday x 1h = 57h actual (06:00~20:00 E=01:00 -> AM3h+PM2h-1h=4h; 08:00~19:00 E=01:00 -> AM1h+PM1h-1h=1h)
 foreach($ms in @($m1,$m2)){
  $cnt=0
  for($r=2;$r -le 32;$r++){
   if($ms.Cells($r,2).Value2 -eq '평일'){
    if($cnt -lt 14){$ms.Cells($r,3).Value2=(6/24);$ms.Cells($r,4).Value2=(20/24);$cnt++}
    elseif($cnt -eq 14){$ms.Cells($r,3).Value2=(8/24);$ms.Cells($r,4).Value2=(19/24);$cnt++}
   }
  }
 }
 # 3월: 10 weekdays x 4h = 40h actual -> +10h = 50h raw -> cap 43h (7h over)
 $cnt=0
 for($r=2;$r -le 32;$r++){
  if($m3.Cells($r,2).Value2 -eq '평일' -and $cnt -lt 10){$m3.Cells($r,3).Value2=(6/24);$m3.Cells($r,4).Value2=(20/24);$cnt++}
 }
 $xl.CalculateFullRebuild()
 Near $m1.Range('F33').Value2 (67/24) '1월 57h+10h=67h'
 Near $m1.Range('M2').Value2 (67/24) '1월 accepted=67h'
 Near $m1.Range('F35').Value2 0 '1월 over=0'
 Near $m2.Range('F31').Value2 (67/24) '2월 57h+10h=67h'
 Near $m2.Range('M2').Value2 (67/24) '2월 accepted=67h'
 Near $m3.Range('F33').Value2 (50/24) '3월 40h+10h=50h'
 Near $m3.Range('M8').Value2 (43/24) '3월 remaining quarter cap=43h'
 Near $m3.Range('M9').Value2 (43/24) '3월 accepted=43h'
 Near $m3.Range('F35').Value2 (7/24) '3월 over=7h'
 Near $m3.Range('M5').Value2 (177/24) 'Q1 sum=177h'
 Near $m3.Range('M7').Value2 (7/24) 'Q1 over=7h'

 # 5. Regeneration to 2028 preserves the non-field 10h formula across all 12 months
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
 $xl.CalculateFullRebuild()
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32};$sum=$last+1
  Near $sh.Range("F$sum").Value2 (10/24) "after 2028 reset ${m}월 nonfield=10h"
 }

 # 6. Bug B1: 급량!O:P delete/overwrite rejected and canonical formulas preserved
 $led=$wb.Worksheets.Item('급량')
 $led.Range('O2').ClearContents()|Out-Null
 Check ($led.Range('O2').HasFormula) 'B1 O2 delete restored formula'
 $led.Range('P2').Value2=999999
 Check ($led.Range('P2').HasFormula) 'B1 P2 overwrite restored formula'
 $led.Range('O31').Value2=12345
 Check ($null -eq $led.Range('O31').Value2) 'B1 O31 below table cleared'

 # 7. Bug B2: 설정!B12 V33AppearanceDamaged is False before and after edit
 Check (-not $xl.Run('V33AppearanceDamaged',$cfg,$cfg.Range('B12'))) 'B2 B12 not damaged initially'
 $cfg.Range('B12').Value2='예'
 Check (-not $xl.Run('V33AppearanceDamaged',$cfg,$cfg.Range('B12'))) 'B2 B12 not damaged after edit'

 # 8. Bug B3: 급량!AA hidden and self-healing on clear/overwrite/error
 Check ([bool]$led.Columns.Item('AA').Hidden) 'B3 AA column hidden'
 $origAA2=[string]$led.Range('AA2').Value2
 $led.Range('AA2:AA8').ClearContents()|Out-Null
 Check ([string]$led.Range('AA2').Value2 -ceq $origAA2) 'B3 AA2 restored after clear'
 $led.Range('AA2').Formula='=NA()'
 Check ([string]$led.Range('AA2').Value2 -ceq $origAA2) 'B3 AA2 restored after #N/A'

 # 9. Bug B4: 설정!B13:B16 auto-restored on clear/overwrite
 foreach($a in 'B13','B14','B15','B16'){
  $before=[string]$cfg.Range($a).Formula
  $cfg.Range($a).ClearContents()|Out-Null
  Check ([string]$cfg.Range($a).Formula -ceq $before) "B4 $a restored after clear"
  $cfg.Range($a).Value2='broken'
  Check ([string]$cfg.Range($a).Formula -ceq $before) "B4 $a restored after overwrite"
 }
 Check ([string]$cfg.Range('B13').Value2 -ceq '정상' -and [string]$cfg.Range('B14').Value2 -ceq '정상' -and [string]$cfg.Range('B15').Value2 -ceq '정상') 'B4 status cells remain 정상'

 Write-Host "V33_FIXED10_PASS=$checks"
 $wb.Close($false);$wb=$null
}finally{if($wb){try{$wb.Close($false)}catch{}};if($xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'candidate changed'}
