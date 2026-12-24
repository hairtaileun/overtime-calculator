param([string]$Workbook,[string]$ExpectedSha256)
$ErrorActionPreference='Stop'
if((Get-FileHash $Workbook).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1;$wb=$null;$checks=0
function Check($ok,$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function V($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function N($s,$a,$v,$label){$x=$s.Range($a).Value2;Check (($x -is [double] -or $x -is [int]) -and [Math]::Abs($x-$v) -lt 1e-7) "$label $($s.Name)!$a actual=$x expected=$v"}
function Pair($sh,$r,$a,$b){
 $sh.Activate();$stage=$sh.Range('S100:T100');$stage.Clear()
 foreach($i in 1,2){
  $v=if($i -eq 1){$a}else{$b};$c=$stage.Cells.Item(1,$i)
  if($v -is [string]){$c.NumberFormat='@';$c.Value2=[string]$v}else{$c.Value2=[double]$v}
 }
 $stage.Copy();$sh.Range("C${r}:D${r}").PasteSpecial(-4163);$xl.CutCopyMode=0;$stage.Clear()
}
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$true);$cfg=$wb.Worksheets.Item('설정')
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32};$sum='F'+($last+4)
  V $cfg 'B6' '예';V $sh 'B2' '휴일'
  V $sh 'C2' (541/1440);N $sh 'C2' (9/24) 'late arrival corrected';N $sh $sum 0 'arrival only not counted'
  V $sh 'D2' (1079/1440);N $sh 'D2' (18/24) 'early departure corrected';N $sh $sum 1 'full duty'
  foreach($a in 'F2','G2','H2'){N $sh $a 0 'separate duty only'}
  V $sh 'C2' (8/24);V $sh 'D2' (19/24);N $sh 'C2' (8/24) 'early arrival stays';N $sh 'D2' (19/24) 'late departure stays';N $sh $sum 1 'full range counts'
  V $sh 'C2' (32401/86400);N $sh 'C2' (8/24) 'seconds rejected before adjustment'
  Pair $sh 2 (10/24) (17/24);N $sh 'C2' (9/24) 'paste corrected C';N $sh 'D2' (18/24) 'paste corrected D';N $sh $sum 1 'paste duty count'
  Pair $sh 2 (10/24) 'invalid';N $sh 'C2' (9/24) 'invalid paste restores C';N $sh 'D2' (18/24) 'invalid paste restores D'
  $sh.Range('C2').ClearContents();N $sh $sum 0 'departure only not counted'
  V $sh 'C2' (9/24);N $sh $sum 1 'exact arrival'
  V $cfg 'B6' '아니오';Pair $sh 2 (10/24) (17/24);N $sh 'C2' (10/24) 'switch off no correction';N $sh 'D2' (17/24) 'switch off no correction';Check ($sh.Range($sum).Value2 -eq '') 'duty hidden'
  V $cfg 'B6' '예';N $sh 'C2' (10/24) 'switch on not retroactive';N $sh 'D2' (17/24) 'switch on not retroactive';N $sh $sum 0 'incomplete old record not counted'
  V $sh 'B2' '평일';Pair $sh 2 (10/24) (17/24);N $sh 'C2' (10/24) 'weekday unaffected';N $sh 'D2' (17/24) 'weekday unaffected';N $sh $sum 0 'weekday no duty'
  $sh.Range('C2:D2').ClearContents()
 }
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32};$sum='F'+($last+4)
  V $sh 'B2' '휴일';Pair $sh 2 (10/24) (17/24);N $sh $sum 1 'regenerated full duty';$sh.Range('D2').ClearContents();N $sh $sum 0 'regenerated one-sided exclusion'
 }
 Write-Host "DUTY_NATIVE_PASS=$checks"
}finally{if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
