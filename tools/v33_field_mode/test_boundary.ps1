param([string]$Workbook,[string]$ExpectedSha256)
$ErrorActionPreference='Stop'
if((Get-FileHash $Workbook).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1;$wb=$null;$checks=0
function Check($ok,$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function V($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function N($s,$a,$v,$label){Check ([Math]::Abs([double]$s.Range($a).Value2-$v) -lt 0.0000001) "$label $a actual=$($s.Range($a).Value2) expected=$v"}
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$true);$cfg=$wb.Worksheets.Item('설정');$sh=$wb.Worksheets.Item('1월')
 Check ($cfg.Range('B12').Value2 -eq '예' -and $cfg.Range('B12').Validation.Formula1 -match '예[,;]아니오') 'default independent mode'
 V $cfg 'B5' (23/24);V $cfg 'B6' '아니오'
 foreach($mode in '예','아니오'){foreach($cap in 0,4,8,12){
  V $cfg 'B12' $mode;V $cfg 'B2' $cap
  # 08:00 exact, 08:01, 18:59/19:00, holiday 59/60/61, 8h independent.
  foreach($row in @(
   @('평일',480,1110,60,30,30,1,0),
   @('평일',481,1110,60,29,0,0,0),
   @('평일',510,1140,60,30,0,0,1),
   @('평일',510,1080,0,30,0,0,0),
   @('평일',510,1080,60,0,0,0,0),
   @('평일',539,1080,0,1,0,0,0),
   @('평일',539,1140,60,1,0,0,1),
   @('평일',481,1140,60,59,0,0,1),
   @('평일',480,1140,60,60,60,1,1),
   @('평일',540,1139,60,0,0,0,0),
   @('평일',540,1140,60,0,0,0,1),
   @('평일',480,1081,60,1,1,1,0),
   @('평일',240,1380,60,540,540,1,1),
   @('휴일',600,659,0,59,0,0,0),
   @('휴일',600,660,0,60,60,1,0),
   @('휴일',600,661,0,61,61,1,0),
   @('휴일',600,720,60,60,60,1,0)
  )){
   $sh.Range('C2:D2').ClearContents();V $sh 'B2' $row[0];V $sh 'C2' ($row[1]/1440);V $sh 'D2' ($row[2]/1440);V $sh 'E2' ($row[3]/1440)
   $xl.CalculateFullRebuild()
   $f=if($mode -eq '예'){$row[4]}else{$row[5]}
   N $sh 'F2' ([Math]::Min($f,$cap*60)/1440) "$mode cap=$cap $row";N $sh 'G2' $row[6] "$mode $row";N $sh 'H2' $row[7] "$mode $row"
  }
 }}
 V $cfg 'B12' '예';V $cfg 'B2' 8
 $xl.EnableEvents=$false;V $cfg 'B12' 'wrong';$xl.CalculateFullRebuild()
 Check ($cfg.Range('B13').Value2 -eq '설정 오류') 'invalid mode status'
 $xl.EnableEvents=$true;V $cfg 'B12' '예'
 # Reset to another year, ensure reconstructed formulas are new and mode retained.
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
 Check ($cfg.Range('B12').Value2 -eq '예' -and $cfg.Range('B16').Value2 -eq 2028) 'regeneration preserves mode'
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");V $sh 'B2' '평일';V $sh 'C2' (8/24);V $sh 'D2' (18.5/24)
  $xl.CalculateFullRebuild();N $sh 'F2' (30/1440) "regen $m";N $sh 'G2' 1 "regen $m";N $sh 'H2' 0 "regen $m"
  V $sh 'C2' (481/1440);$xl.CalculateFullRebuild(); N $sh 'F2' (29/1440) "regen field 08:01 $m"
  V $cfg 'B12' '아니오';$xl.CalculateFullRebuild(); N $sh 'F2' 0 "regen nonfield 08:01 $m";V $cfg 'B12' '예'
 }
 Write-Host "BOUNDARY_NATIVE_PASS=$checks"
}finally{if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
