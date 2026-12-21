#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$p=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=$null;$wb=$null;$checks=0
function OK($condition,[string]$label){if(-not $condition){throw "FAIL $label"};$script:checks++;Write-Host "PASS $label"}
function SetV($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function Calc{$xl.CalculateFullRebuild()}
function Numeric($s,$a,[double]$v,[string]$label){$x=$s.Range($a).Value2;OK (($x -is [double] -or $x -is [int]) -and [Math]::Abs($x-$v) -lt 1e-7) "$label (actual=$x)"}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($p,0,$true);$cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량');$s=$wb.Worksheets.Item('1월');$feb=$wb.Worksheets.Item('2월')
 SetV $s 'B2' '평일';SetV $s 'C2' (7/24);SetV $s 'D2' (7/24);Calc
 foreach($a in 'F2','G2','H2'){Numeric $s $a 0 "equal times $a"};OK ($s.Range('N2').Value2 -ne '') 'equal times flagged'
 $s.Range('D2').ClearContents();Calc;Numeric $s 'G2' 1 'single morning input retained'
 foreach($a in 'C2','D2','E2'){
  SetV $s 'C2' (7/24);SetV $s 'D2' (20/24);SetV $s 'E2' (1/24);$s.Range($a).Formula='=NA()';Calc
  foreach($b in 'F2','G2','H2'){Numeric $s $b 0 "Excel error $a $b"};OK ($s.Range('N2').Value2 -ne '') "Excel error flagged $a";Numeric $s 'F33' 0 'monthly total numeric'
 }
 $s.Range('C2:D2').ClearContents();$s.Range('E2').Formula='=IF($B2="평일",TIME(1,0,0),0)'
 SetV $feb 'I30' 'invalid';Calc;OK ($feb.Range('N30').Value2 -eq '없는 날짜') 'nonexistent note flagged';$feb.Range('I30').ClearContents()
 SetV $feb 'E30' 0.125;Calc;OK ($feb.Range('N30').Value2 -eq '없는 날짜') 'nonexistent exclusion flagged'
 $cfg.Range('B8').Formula='=NA()';$cfg.Range('B9').Formula='=NA()';Calc
 OK ($cfg.Range('B13').Value2 -eq '정상' -and $cfg.Range('B14').Value2 -eq '정상') 'inactive bad quarter caps ignored'
 SetV $cfg 'B10' '예';SetV $cfg 'B11' '예';Calc;OK ($cfg.Range('B13').Value2 -eq '설정 오류' -and $cfg.Range('B14').Value2 -eq '설정 오류') 'active bad quarter caps flagged'
 SetV $cfg 'B10' '아니오';SetV $cfg 'B11' '아니오';SetV $cfg 'B8' 177;SetV $cfg 'B9' 60
 # Ledger orphan and Excel errors.
 SetV $led 'B20' 7000;Calc;OK ($led.Range('P20').Value2 -eq '사용처 누락') 'orphan amount flagged';$led.Range('B20').ClearContents()
 $led.Range('B2').Formula='=NA()';Calc;OK ($led.Range('P2').Value2 -eq '금액 오류') 'ledger Excel error flagged';$led.Range('B2').ClearContents()
 SetV $led 'A31' '001';SetV $led 'A32' '1';SetV $s 'J2' '001';SetV $s 'K2' 3000;SetV $s 'J3' '1';SetV $s 'K3' 4000;Calc
 Numeric $led 'O31' 3000 '001 exact';Numeric $led 'O32' 4000 '1 exact'
 SetV $led 'A33' ('a'*260);OK (-not $led.Range('A33').Value2) 'long name rejected'
 SetV $led 'A33' '   ';OK (-not $led.Range('A33').Value2) 'whitespace name rejected'
 SetV $led 'B31' 10000;SetV $led 'B32' 20000
 # Simulate invalid name-only reorder with one compound range edit.
 $arr=New-Object 'object[,]' 2,1;$arr[0,0]='1';$arr[1,0]='001';$led.Range('A31:A32').Value2=$arr;Calc
 OK ($led.Range('A31').Value2 -ceq '001' -and $led.Range('A32').Value2 -ceq '1') 'name-only reorder rolled back';Numeric $led 'B31' 10000 'grant remains on vendor'
 # Duplicate bulk paste restores both names AND amounts.
 $arr=New-Object 'object[,]' 2,2;$arr[0,0]='001';$arr[0,1]=777;$arr[1,0]='001';$arr[1,1]=888;$led.Range('A31:B32').Value2=$arr;Calc
 OK ($led.Range('A32').Value2 -ceq '1') 'duplicate paste names rolled back';Numeric $led 'B31' 10000 'duplicate paste amounts rolled back';Numeric $led 'B32' 20000 'second amount retained'
 # Actual table row deletion (history in row 31).
 $tbl=$led.ListObjects.Item('V33Ledger');$tbl.ListRows.Item(30).Delete();Calc
 OK ($led.Range('A31').Value2 -ceq '001' -and $led.Range('A32').Value2 -ceq '1') 'physical deletion rejected';Numeric $led 'O31' 3000 'history retained after deletion';Numeric $led 'B32' 20000 'other grant retained'
 # A corrupted first formula cannot seed a new row.
 SetV $led 'O2' 1234;SetV $led 'A33' 'new place';SetV $s 'J4' 'new place';SetV $s 'K4' 4444;Calc;Numeric $led 'O33' 4444 'canonical new row formula'
 # Date literal plus complete-row sort: date and attendance travel together.
 SetV $s 'C2' (7/24);SetV $s 'C3' (6/24);SetV $s 'E2' (1.5/24);SetV $s 'E3' (2/24);Calc
 $oldDate=$s.Range('A2').Value2;$oldDate2=$s.Range('A3').Value2
 OK (-not $s.Range('A2').HasFormula -and $oldDate -is [double]) 'real Excel date'
 $s.Range('A2:K32').Sort($s.Range('A2'),2,[Type]::Missing,[Type]::Missing,1,[Type]::Missing,1,2)|Out-Null;Calc
 $r1=0;$r2=0;for($r=2;$r -le 32;$r++){if($s.Cells.Item($r,1).Value2 -eq $oldDate){$r1=$r};if($s.Cells.Item($r,1).Value2 -eq $oldDate2){$r2=$r}}
 OK ($r1 -gt 0 -and $r2 -gt 0) 'dates retained';Numeric $s ('C'+$r1) (7/24) 'date 1 retains attendance';Numeric $s ('C'+$r2) (6/24) 'date 2 retains attendance';Numeric $s ('E'+$r1) (1.5/24) 'date 1 retains exclusion'
 # B1/B15 concurrent writes cannot bypass the authoritative year even with events off.
 $xl.EnableEvents=$false;SetV $cfg 'B1' 2028;SetV $cfg 'B15' 2028;Calc;OK ($cfg.Range('B12').Value2 -eq '설정 오류') 'dual year edit rejected'
 SetV $cfg 'B1' 2027;$cfg.Range('B15').Formula='=V33GeneratedYear';$xl.EnableEvents=$true;Calc
 # Failure injection after 3 months proves transactional rollback, independent of confirmation UI.
 $s=$wb.Worksheets.Item('1월');SetV $s 'I2' 'retain';SetV $led 'B31' 10000
 $failed=$false;try{$xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true,3)|Out-Null}catch{$failed=$true};Calc
 OK $failed 'forced failure observed';Numeric $cfg 'B1' 2027 'rollback year';OK ($s.Range('I2').Value2 -eq 'retain') 'rollback note';Numeric $led 'B31' 10000 'rollback ledger'
 # Regeneration restores formulas rather than carrying a manually overwritten result.
 SetV $s 'F2' 1234;$xl.EnableEvents=$false;SetV $led 'B50' 9999;SetV $led 'Q50' 'orphan';$xl.EnableEvents=$true
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;Calc
 OK ($s.Range('F2').HasFormula -and $led.Range('O2').HasFormula) 'canonical formulas restored';OK (-not $led.Range('B50').Value2 -and -not $led.Range('Q50').Value2) 'outside table cleared'
 OK ($feb.Range('A30').Value2 -is [double]) 'leap day real date';OK ($cfg.Range('B15').Value2 -eq 2028) 'generated year authoritative'
 $wb.Close($false);$wb=$null;Write-Host "V33_INTEGRITY_PASS=$checks"
}finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate changed'}
