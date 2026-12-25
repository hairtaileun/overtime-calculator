#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=$null;$wb=$null;$probe=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Near($actual,[double]$expected,[string]$label){Check (($null -ne $actual) -and ($actual -is [double] -or $actual -is [int]) -and [Math]::Abs([double]$actual-$expected) -lt 1e-7) "$label expected=$expected actual=$actual"}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($path,0,$true)
 $cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량');$m1=$wb.Worksheets.Item('1월');$m2=$wb.Worksheets.Item('2월');$m3=$wb.Worksheets.Item('3월')

 # 1. Headers & clean blank E column across all 12 months
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  Check ([string]$sh.Range('E1').Value2 -ceq '추가제외') "${m}월 E1=추가제외"
  Check (-not $sh.Range('E2').HasFormula -and $null -eq $sh.Range('E2').Value2) "${m}월 E2 blank"
  Check (-not $sh.Range("E$last").HasFormula -and $null -eq $sh.Range("E$last").Value2) "${m}월 E$last blank"
 }

 # 2. V33AppearanceDamaged must be False on all canonical input ranges (including new DV formulas!)
 foreach($r in 1..12){Check (-not $xl.Run('V33AppearanceDamaged',$cfg,$cfg.Range("B$r"))) "설정!B$r not damaged"}
 Check (-not $xl.Run('V33AppearanceDamaged',$m1,$m1.Range('B2:E5,I2:K5'))) '1월 inputs not damaged'

 # 3. Improvement #1: Shorthand time input on C, D, E and 설정!B4:B5
 # 1월 row 5 = 2027-01-04 (Mon, 평일), 현업 기본값 (04:00~20:00, B12=예)
 $m1.Range('C5').Value2=600
 $m1.Range('D5').Value2=2000
 Near $m1.Range('C5').Value2 (6/24) 'C5 600->06:00'
 Near $m1.Range('D5').Value2 (20/24) 'D5 2000->20:00'
 Near $m1.Range('F5').Value2 (4/24) '현업 06:00~20:00 blank E => 4:00'
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) '현업 06:00~20:00 meals=2'

 # Add 30 min extra exclusion via shorthand '30'
 $m1.Range('E5').Value2=30
 Near $m1.Range('E5').Value2 (30/1440) 'E5 30->00:30'
 Near $m1.Range('F5').Value2 (3.5/24) '현업 06:00~20:00 E=30 => 3:30'

 # Add 1h 30m extra exclusion via shorthand '130'
 $m1.Range('E5').Value2=130
 Near $m1.Range('E5').Value2 (90/1440) 'E5 130->01:30'
 Near $m1.Range('F5').Value2 (2.5/24) '현업 06:00~20:00 E=130 => 2:30'

 # Delete E5 -> allowed, clears to blank, restores 4:00!
 $m1.Range('E5').ClearContents()|Out-Null
 Check ($null -eq $m1.Range('E5').Value2) 'E5 clear allowed'
 Near $m1.Range('F5').Value2 (4/24) 'E5 cleared => 4:00'

 # Invalid shorthand rejected & rolled back
 $m1.Range('C5').Value2=8     # single digit invalid for C
 Near $m1.Range('C5').Value2 (6/24) 'C5=8 rejected'
 $m1.Range('C5').Value2=860   # minute 60 invalid
 Near $m1.Range('C5').Value2 (6/24) 'C5=860 rejected'
 $m1.Range('D5').Value2=2400  # 24:00 invalid
 Near $m1.Range('D5').Value2 (20/24) 'D5=2400 rejected'
 $m1.Range('E5').Value2=60    # 60 ambiguous, invalid
 Check ($null -eq $m1.Range('E5').Value2) 'E5=60 rejected'

 # Field early arrival 0830~1900 with blank E => 0:30
 $m1.Range('C5').Value2=830;$m1.Range('D5').Value2=1900
 Near $m1.Range('F5').Value2 (0.5/24) '현업 830~1900 blank E => 0:30'

 # Holiday duty B6=예 with shorthand 1000 & 1630 -> normalized to 09:00 & 18:00, 휴근=1!
 $m1.Range('C2').Value2=1000;$m1.Range('D2').Value2=1630
 Near $m1.Range('C2').Value2 (9/24) 'holiday B6=예 1000->09:00'
 Near $m1.Range('D2').Value2 (18/24) 'holiday B6=예 1630->18:00'
 Check ($m1.Range('F36').Value2 -eq 1) 'holiday duty counted with blank E'

 # 4. Settings shorthand B4=600, B5=2300 + Non-field mode (B12=아니오, B6=아니오)
 $cfg.Range('B4').Value2=600;$cfg.Range('B5').Value2=2300;$cfg.Range('B6').Value2='아니오';$cfg.Range('B12').Value2='아니오'
 Near $cfg.Range('B4').Value2 (6/24) 'B4 600->06:00'
 Near $cfg.Range('B5').Value2 (23/24) 'B5 2300->23:00'
 $m1.Range('C2:D2').ClearContents()|Out-Null
 $m1.Range('C5').Value2=800;$m1.Range('D5').Value2=1930
 Near $m1.Range('F5').Value2 (1.5/24) '비현업 800~1930 blank E => 1:30'
 Near $m1.Range('F33').Value2 (11.5/24) '비현업 monthly raw = 10h + 1:30 = 11:30'
 $m1.Range('E5').Value2=30
 Near $m1.Range('F5').Value2 (1/24) '비현업 800~1930 E=30 => 1:00'

 # Holiday B6=아니오 with blank E (no 1h deduction!) vs E=100 (1h lunch)
 $m1.Range('C2').Value2=900;$m1.Range('D2').Value2=1200
 Near $m1.Range('F2').Value2 (3/24) '휴일 900~1200 blank E => 3:00'
 Check ($m1.Range('G2').Value2 -eq 1) '휴일 900~1200 meal=1'
 $m1.Range('E2').Value2=100
 Near $m1.Range('F2').Value2 (2/24) '휴일 900~1200 E=100 => 2:00'
 $m1.Range('C2').Value2=900;$m1.Range('D2').Value2=1059;$m1.Range('E2').Value2=100
 Near $m1.Range('F2').Value2 0 '비현업 휴일 net 59m => 0:00'
 Check ($m1.Range('G2').Value2 -eq 0) '휴일 net 59m meal=0'

 # 5. Regeneration to 2028 preserves blank E, v3.4 formulas, and leap day 2/29
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
 Check ($null -eq $m2.Range('E30').Value2 -and -not $m2.Range('E30').HasFormula) '2028 2/29 E30 blank'
 $m2.Range('C30').Value2=800;$m2.Range('D30').Value2=1930
 Near $m2.Range('F30').Value2 (1.5/24) '2028 2/29 비현업 800~1930 => 1:30'

 # 6. Check all non-empty cells in 설정!A1:K55 have zero text clipping
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 $seen=New-Object 'System.Collections.Generic.HashSet[string]'
 for($row=1;$row -le 55;$row++){
  for($col=1;$col -le 11;$col++){
   $cell=$cfg.Cells.Item($row,$col).MergeArea.Cells.Item(1,1)
   $addr=$cell.Address($false,$false)
   if(-not $seen.Add($addr)){continue}
   if([string]::IsNullOrEmpty([string]$cell.Text)){continue}
   $req=MeasureText $scratch $cell;$avail=[double]$cell.MergeArea.Height
   Check ($req -le $avail+0.1) "설정!$addr not clipped (req=$req avail=$avail)"
  }
 }
 $probe.Close($false);$probe=$null

 Write-Host "V34_DEV_PASS=$checks"
 $wb.Close($false);$wb=$null
}finally{if($probe){try{$probe.Close($false)}catch{}};if($wb){try{$wb.Close($false)}catch{}};if($xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'candidate changed'}
