param([string]$Workbook,[string]$ExpectedSha256)
$ErrorActionPreference='Stop';$script:checks=0
function Check([bool]$ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Near($actual,[double]$expected,[string]$label){Check ((-not ($actual -is [string])) -and [Math]::Abs([double]$actual-$expected) -lt 1e-8) "$label actual=$actual expected=$expected"}
if((Get-FileHash -LiteralPath $Workbook).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1;$wb=$null
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$true);$cfg=$wb.Worksheets.Item('설정');$m=$wb.Worksheets.Item('1월');$led=$wb.Worksheets.Item('급량')
 foreach($case in @(@(5,6,20,1,4,2),@(6,6,20,1.5,3.5,2),@(7,9,18,1,0,0),@(2,9,18,0,0,0))){
  $row=[int]$case[0];$m.Range("C$row").Value2=[double]$case[1]/24;$m.Range("D$row").Value2=[double]$case[2]/24;$m.Range("E$row").Value2=[double]$case[3]/24
  $xl.Calculate();Near $m.Range("F$row").Value2 ($case[4]/24) "guide daily overtime $row";Near ($m.Range("G$row").Value2+$m.Range("H$row").Value2) $case[5] "guide daily meals $row"
 }
 Near $m.Range('F36').Value2 1 'guide duty count'
 $led.Range('C2').Value2=50000.0;$m.Range('J5').Value2=[string]$led.Range('A2').Value2;$m.Range('K5').Value2=7000.0;$xl.Calculate();Near $led.Range('O2').Value2 7000 'guide ledger used';Near $led.Range('P2').Value2 43000 'guide ledger remaining'
 # The exact recommended value-paste sequence applies the general example.
 $cfg.Activate();$cfg.Range('G2:G12').Copy();$cfg.Range('B1').PasteSpecial(-4163);$xl.Calculate()
 Check ([string]$cfg.Range('B6').Value2 -ceq '아니오') 'general holiday switch';Check ([string]$cfg.Range('B10').Value2 -ceq '아니오') 'general meal quarter';Check ([string]$cfg.Range('B11').Value2 -ceq '예') 'general overtime quarter';Near $cfg.Range('B5').Value2 (23/24) 'general cutoff';Near $m.Range('F2').Value2 (8/24) 'prior holiday recalculated';Check ([string]$m.Range('E36').Value2 -ceq '') 'duty hidden';Near $m.Range('G2').Value2 1 'general holiday meal'
 $cfg.Range('B1').Value2=2028.0;$xl.Calculate();Near $cfg.Range('B15').Value2 2027 'year only pending';Near $m.Range('F2').Value2 (8/24) 'pending year calculation';
 Write-Host "GUIDE_EXAMPLES_PASS $script:checks"
}finally{if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
if((Get-FileHash -LiteralPath $Workbook).Hash -ine $ExpectedSha256){throw 'candidate changed'}
