#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$p=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=$null;$wb=$null;$checks=0
function OK($condition,[string]$label){if(-not $condition){throw "FAIL $label"};$script:checks++;Write-Host "PASS $label"}
function SetV($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function SetMatrix($range,$values){
 $sh=$range.Worksheet;$sh.Activate();$rows=$values.GetLength(0);$cols=$values.GetLength(1)
 $stage=$sh.Range('S100').Resize($rows,$cols);$stage.ClearFormats()
 for($i=0;$i -lt $rows;$i++){for($j=0;$j -lt $cols;$j++){
  $val=$values.GetValue($i,$j);$cell=$stage.Cells.Item($i+1,$j+1)
  if($val -is [string]){$cell.NumberFormat='@';$cell.Value2=[string]$val;OK ($cell.Value2 -ceq $val) 'native paste source text'}
  else{$cell.Value2=[double]$val;OK ([math]::Abs([double]$cell.Value2-$val) -lt 1e-7) 'native paste source number'}
 }}
 $stage.Copy();$range.PasteSpecial(-4163);$xl.CutCopyMode=0;$stage.Clear()
}
function Calc{$xl.CalculateFullRebuild()}
function RestoreRow($sh,[int]$row,$values){
 for($col=1;$col -le 11;$col++){
  $v=$values.GetValue($values.GetLowerBound(0),($values.GetLowerBound(1)+$col-1));$cell=$sh.Cells.Item($row,$col)
  if($null -eq $v -or ($v -is [string] -and $v -eq '')){$cell.ClearContents()}
  elseif($v -is [string]){$cell.Formula2=[string]$v}
  else{$cell.Value2=[double]$v}
 }
}
function Numeric($s,$a,[double]$v,[string]$label){$x=$s.Range($a).Value2;OK (($x -is [double] -or $x -is [int]) -and [Math]::Abs($x-$v) -lt 1e-7) "$label (actual=$x)"}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($p,0,$true);$cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량');$s=$wb.Worksheets.Item('1월');$feb=$wb.Worksheets.Item('2월')
 OK ($cfg.Range('B2').NumberFormat -eq '0' -and $cfg.Range('B3').NumberFormat -eq '0') 'integer cap display'
 OK ($cfg.Range('B6').Value2 -eq '예' -and $cfg.Range('A6').Value2 -eq '휴일근무수당') 'holiday allowance default'
 foreach($sh in $wb.Worksheets){$sh.Activate();OK $xl.ActiveWindow.DisplayGridlines "$($sh.Name) gridlines"}
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월');$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  OK (($xl.WorksheetFunction.CountA($sh.Range('N1:O'+($last+4)))) -eq 0) "$m diagnostic columns empty"
  OK ($sh.Range('E'+($last+1)).Value2 -eq '인정초근' -and -not $sh.Range('D'+($last+1)).Value2) "$m summaries moved"
  foreach($a in 'B2','C2','D2','E2','J2','K2'){OK ($sh.Range($a).Validation.ShowError -and -not $sh.Range($a).Validation.ShowInput) "$m $a stop no memo"}
  OK ($sh.Range('C2').NumberFormat -eq 'hh:mm' -and $sh.Range('D2').NumberFormat -eq 'hh:mm') "$m minute display"
 }
 foreach($a in 'B1','B2','B3','B4','B5','B6','B7','B8','B9','B10','B11','B12'){OK ($cfg.Range($a).Validation.ShowError -and -not $cfg.Range($a).Validation.ShowInput) "settings $a stop no memo"}
 SetV $cfg 'B5' (23/24);SetV $cfg 'B6' '아니오'
 # Native data-validation predicates, then event-level restore of invalid changes.
 SetV $s 'B2' '평일';SetV $s 'C2' (7/24);SetV $s 'D2' (20/24)
 SetV $s 'C2' (25201/86400);Numeric $s 'C2' (7/24) 'seconds rejected'
 SetV $s 'D2' (72059/86400);Numeric $s 'D2' (20/24) 'seconds at end rejected'
 SetV $s 'D2' (7/24);Numeric $s 'D2' (20/24) 'equal times rejected'
 SetV $s 'D2' (6/24);Numeric $s 'D2' (20/24) 'reverse time rejected'
 SetV $s 'C2' 'abc';Numeric $s 'C2' (7/24) 'text rejected'
 $s.Range('C2').Formula='=NA()';Numeric $s 'C2' (7/24) 'Excel error rejected'
 SetV $s 'E2' (-1/24);Numeric $s 'E2' (1/24) 'negative exclusion rejected'
 SetV $s 'B2' 'typo';OK ($s.Range('B2').Value2 -eq '평일') 'invalid day type rejected'
 $arr=New-Object 'object[,]' 1,2;$arr[0,0]=6/24;$arr[0,1]=21/24;SetMatrix ($s.Range('C2:D2')) $arr;Calc;Numeric $s 'C2' (6/24) 'valid native paste start';Numeric $s 'D2' (21/24) 'valid native paste end'
 SetV $s 'C2' (7/24);SetV $s 'D2' (20/24)
 # Paste invalid second together with a valid modification: restore whole range.
 $arr=New-Object 'object[,]' 1,2;$arr[0,0]=6/24;$arr[0,1]=72001/86400;SetMatrix ($s.Range('C2:D2')) $arr;Calc
 Numeric $s 'C2' (7/24) 'compound paste entire restore start';Numeric $s 'D2' (20/24) 'compound paste entire restore end'
 $s.Range('D2').ClearContents();Calc;Numeric $s 'G2' 1 'single morning retained'
 SetV $s 'D2' (20/24)
 SetV $feb 'I30' 'invalid';OK (-not $feb.Range('I30').Value2) 'nonexistent note rejected'
 SetV $feb 'E30' 0.125;OK ($feb.Range('E30').HasFormula) 'nonexistent exclusion rejected'
 SetV $feb 'C30' (7/24);OK (-not $feb.Range('C30').Value2) 'nonexistent time rejected'
 SetV $cfg 'B2' 8.5;Numeric $cfg 'B2' 8 'fractional daily cap rejected'
 SetV $cfg 'B3' (67/24);Numeric $cfg 'B3' 67 'Excel time serial cap rejected'
 SetV $cfg 'B8' 177.5;Numeric $cfg 'B8' 177 'fractional quarter cap rejected'
 SetV $cfg 'B4' (23.5/24);Numeric $cfg 'B4' (4/24) 'start after end rejected'
 SetV $cfg 'B10' 'typo';OK ($cfg.Range('B10').Value2 -eq '아니오') 'invalid quarter switch rejected'
 SetV $s 'K2' 7000;OK (-not $s.Range('K2').Value2) 'orphan monthly amount rejected'
 SetV $s 'J2' 'unknown';OK (-not $s.Range('J2').Value2) 'unknown vendor rejected'
 $vendor=[string]$led.Range('A2').Value2;SetV $s 'J2' $vendor;SetV $s 'K2' 7000;Calc;Numeric $led 'O2' 7000 'amount counted'
 SetV $s 'K2' 'abc';Numeric $s 'K2' 7000 'monthly bad amount restored'
 $s.Range('J2').ClearContents();OK ($s.Range('J2').Value2 -eq $vendor) 'orphan deletion restored'
 SetV $led 'B20' 7000;OK (-not $led.Range('B20').Value2) 'orphan ledger rejected'
 $led.Range('B2').Formula='=NA()';OK (-not $led.Range('B2').Value2) 'ledger error restored'
 # Without event handling, the native validation predicate and formula defense still reject/exclude data.
 $saved=$s.Range('A2:K2').Formula2;$xl.EnableEvents=$false
 SetV $s 'C2' (25201/86400);Calc;OK (-not $s.Range('C2').Validation.Value) 'native input seconds predicate';foreach($a in 'F2','G2','H2'){Numeric $s $a 0 "bypass seconds formula guard $a"}
 SetV $s 'C2' (7/24);$s.Range('D2').Formula='=NA()';Calc;foreach($a in 'F2','G2','H2'){Numeric $s $a 0 "bypass Excel error $a"}
 SetV $s 'D2' (20/24);SetV $s 'K2' -42;Calc;Numeric $led 'O2' 0 'bypass negative amount excluded'
 $fmt=$s.Range('K2').NumberFormat;$s.Range('K2').NumberFormat='@';SetV $s 'K2' '123';Calc;Numeric $led 'O2' 0 'bypass numeric text amount excluded';$s.Range('K2').NumberFormat=$fmt
 RestoreRow $s 2 $saved;$xl.EnableEvents=$true;Calc
 # Holiday compensation inverted: existing calculation and separate count.
 SetV $s 'B2' '휴일';SetV $s 'C2' (7/24);SetV $s 'D2' (10/24);SetV $cfg 'B6' '아니오';Calc
 Numeric $s 'F2' (3/24) 'holiday without allowance overtime';Numeric $s 'G2' 1 'holiday without allowance meal';OK ($s.Range('E36').Value2 -eq '' -and $s.Range('F36').Value2 -eq '') 'no separate duty'
 SetV $cfg 'B6' '예';Calc;Numeric $s 'F2' 0 'holiday with allowance no overtime';Numeric $s 'G2' 0 'holiday with allowance no meal';Numeric $s 'F36' 0 'existing incomplete duty not counted'
 $s.Range('D2').ClearContents();Calc;Numeric $s 'F36' 0 'single start holiday not counted'
 SetV $cfg 'B6' '아니오'
 # Original integrity: exact text vendor IDs and complete rollback.
 SetV $led 'A31' '001';SetV $led 'A32' '1';SetV $s 'J3' '001';SetV $s 'K3' 3000;SetV $s 'J4' '1';SetV $s 'K4' 4000;Calc
 Numeric $led 'O31' 3000 '001 literal';Numeric $led 'O32' 4000 '1 literal'
 SetV $led 'A33' ('a'*260);OK (-not $led.Range('A33').Value2) 'long name rejected';SetV $led 'A33' '   ';OK (-not $led.Range('A33').Value2) 'whitespace name rejected'
 SetV $led 'B31' 10000;SetV $led 'B32' 20000
 $arr=New-Object 'object[,]' 2,1;$arr[0,0]='1';$arr[1,0]='001';SetMatrix ($led.Range('A31:A32')) $arr;Calc
 OK ($led.Range('A31').Value2 -ceq '001' -and $led.Range('A32').Value2 -ceq '1') 'name-only reorder restored';Numeric $led 'B31' 10000 'grant retains vendor'
 $arr=New-Object 'object[,]' 2,2;$arr[0,0]='001';$arr[0,1]=777;$arr[1,0]='001';$arr[1,1]=888;SetMatrix ($led.Range('A31:B32')) $arr;Calc
 OK ($led.Range('A32').Value2 -ceq '1') 'duplicate paste restored';Numeric $led 'B31' 10000 'first amount restored';Numeric $led 'B32' 20000 'second amount restored'
 $tbl=$led.ListObjects.Item('V33Ledger');$tbl.ListRows.Item(30).Delete();Calc
 OK ($led.Range('A31').Value2 -ceq '001' -and $led.Range('A32').Value2 -ceq '1') 'physical deletion rejected';Numeric $led 'O31' 3000 'history retained';Numeric $led 'B32' 20000 'other grant retained'
 SetV $led 'O2' 1234;SetV $led 'A33' 'new place';SetV $s 'J5' 'new place';SetV $s 'K5' 4444;Calc;Numeric $led 'O33' 4444 'canonical new row formula'
 SetV $s 'C3' (6/24);SetV $s 'E2' (1.5/24)
 $oldDate=$s.Range('A2').Value2;$oldDate2=$s.Range('A3').Value2
 $s.Range('A2:K32').Sort($s.Range('A2'),2,[Type]::Missing,[Type]::Missing,1,[Type]::Missing,1,2)|Out-Null;Calc
 $r1=0;$r2=0;for($r=2;$r -le 32;$r++){if($s.Cells.Item($r,1).Value2 -eq $oldDate){$r1=$r};if($s.Cells.Item($r,1).Value2 -eq $oldDate2){$r2=$r}}
 OK ($r1 -gt 0 -and $r2 -gt 0) 'dates retained';Numeric $s ('C'+$r1) (7/24) 'sort retains date1';Numeric $s ('C'+$r2) (6/24) 'sort retains date2';Numeric $s ('E'+$r1) (1.5/24) 'sort retains exclusion'
 $s.Activate();$s.Range('I2').Select();OK ($s.Range('A2').Value2 -eq $oldDate -and $s.Range('A3').Value2 -eq $oldDate2) 'fixed calendar restored before next input'
 SetV $s 'I2' 'retain';$failed=$xl.Run("'$($wb.Name)'!V33TestRollback",2028,3);Calc
 OK $failed 'forced reset rollback';Numeric $cfg 'B1' 2027 'reset rollback year';OK ($s.Range('I2').Value2 -eq 'retain') 'reset rollback note';Numeric $led 'B31' 10000 'reset rollback ledger'
 SetV $s 'F2' 1234;$xl.EnableEvents=$false;SetV $led 'B50' 9999;SetV $led 'Q50' 'orphan';$xl.EnableEvents=$true
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;Calc
 OK ($s.Range('F2').HasFormula -and $led.Range('O2').HasFormula) 'canonical formulas restored';OK (-not $led.Range('B50').Value2 -and -not $led.Range('Q50').Value2) 'outside table cleared'
 OK ($feb.Range('A30').Value2 -is [double]) 'leap day real date';Numeric $cfg 'B16' 2028 'year authoritative'
 $wb.Close($false);$wb=$null;Write-Host "V33_INPUT_UI_PASS=$checks"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate changed'}

