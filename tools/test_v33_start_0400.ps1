param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$script:Checks=0
function Check([bool]$ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:Checks++}
function Near($actual,[double]$expected,[string]$label){Check (($null -ne $actual) -and ($actual -isnot [string]) -and [Math]::Abs([double]$actual-$expected) -lt 1e-8) "$label actual=$actual expected=$expected"}
if((Get-FileHash -LiteralPath $Workbook).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1;$wb=$null
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$true);$cfg=$wb.Worksheets.Item('설정')
 foreach($a in 'B4','F5'){Near $cfg.Range($a).Value2 (4/24) "$a default value";Check ($cfg.Range($a).Text -ceq '04:00') "$a display"}
 Near $cfg.Range('G5').Value2 (6/24) 'general preserved';Check ($cfg.Range('G5').Text -ceq '06:00') 'general display'
 foreach($a in 'B12','B13','B14'){Check ($cfg.Range($a).Value2 -ceq '정상') "$a valid"}
 $cases=@(@(239,360),@(240,360),@(241,359),@(300,300),@(360,240),@(420,180))
 foreach($month in 1..12){
  $s=$wb.Worksheets.Item("$month`월");$row=2;$total=0
  foreach($c in $cases){
   $s.Range("B$row").Value2='평일';$s.Range("C$row").Value2=[double]$c[0]/1440;$s.Range("D$row").Value2=20/24;$s.Range("E$row").Value2=1/24
   $xl.Calculate()
   Near $s.Range("F$row").Value2 ($c[1]/1440) "$month/$row overtime";Near $s.Range("G$row").Value2 1 "$month/$row morning";Near $s.Range("H$row").Value2 1 "$month/$row evening"
   $total+=$c[1];$row++
  }
  Near $s.Range('M2').Value2 ($total/1440) "$month monthly accepted"
 }
 $s=$wb.Worksheets.Item('1월');$s.Range('B8').Value2='휴일';$s.Range('C8').Value2=239/1440;$s.Range('D8').Value2=301/1440;$s.Range('E8').Value2=0
 $xl.Calculate();Near $s.Range('F8').Value2 0 'duty yes no overtime';Near $s.Range('G8').Value2 0 'duty yes no meal'
 $cfg.Range('B6').Value2='아니오';$xl.Calculate();Near $s.Range('F8').Value2 (61/1440) 'holiday 04 cutoff';Near $s.Range('G8').Value2 1 'holiday 61 minutes meal'
 foreach($preset in @(@('G',6,4),@('F',4,6))){
  $cfg.Activate();$cfg.Range(($preset[0]+'2:'+$preset[0]+'12')).Copy();$cfg.Range('B1').PasteSpecial(-4163);$xl.Calculate()
  Near $cfg.Range('B4').Value2 ($preset[1]/24) "$($preset[0]) preset applied";Near $s.Range('F2').Value2 ($preset[2]/24) "$($preset[0]) calculation updated";Near $s.Range('C2').Value2 (239/1440) "$($preset[0]) attendance preserved"
 }
 Write-Host "V33_START_0400_PASS=$script:Checks"
}finally{if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
if((Get-FileHash -LiteralPath $Workbook).Hash -ine $ExpectedSha256){throw 'candidate changed'}
