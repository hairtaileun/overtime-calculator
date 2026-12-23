#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$Digest)
$ErrorActionPreference='Stop'
$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path).Hash -ine $Digest){throw 'Input digest mismatch'}
$script:wb=$null;$xl=$null;$script:PASS=0;$script:FAIL=0;$script:EX=0;$script:case=''
function Log([string]$id,$data){Write-Host ("EVIDENCE|"+$script:case+"|"+$id+"|"+(ConvertTo-Json -InputObject $data -Compress -Depth 5))}
function Test([string]$id,[bool]$ok,$data){if($ok){$script:PASS++;$st='PASS'}else{$script:FAIL++;$st='FAIL'};Write-Host ("AUDIT_"+$st+"|"+$script:case+"|"+$id+"|"+(ConvertTo-Json -InputObject $data -Compress -Depth 5))}
function V($s,$a){$s.Range($a).Value2}
function Put($s,$a,$v){if($null -eq $v){$s.Range($a).ClearContents()}elseif($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function Calc{$xl.CalculateFullRebuild()}
function M([int]$m){$wb.Worksheets.Item("$($m)월")}
function Cfg{$wb.Worksheets.Item('설정')}
function Ledger{$wb.Worksheets.Item('급량')}
function T($s,$r,$a,$b){Put $s "B$r" '평일';Put $s "C$r" ($a/1440);Put $s "D$r" ($b/1440);Calc}
function Near($a,$b){($a -is [double] -or $a -is [int]) -and [math]::Abs($a-$b) -lt 0.0000001}
function Empty($v){$null -eq $v -or $v -ceq ''}
function ReadCells($s,[string[]]$cells){$d=[ordered]@{};foreach($a in $cells){$v=V $s $a;$d[$a]=@{value=$v;formula=[bool]$s.Range($a).HasFormula;type=if($null -eq $v){'null'}else{$v.GetType().Name}}};$d}
function OpenCase([string]$name,[scriptblock]$body){
 $script:case=$name;Write-Host "CASE_BEGIN|$name"
 $copy=Join-Path (Split-Path $path) ("independent-"+[guid]::NewGuid()+'.xlsm');Copy-Item -LiteralPath $path -Destination $copy
 try{$script:wb=$xl.Workbooks.Open($copy,0,$false);$xl.EnableEvents=$true;$xl.Calculation=-4105;& $body}
 catch{$script:EX++;Write-Host ("AUDIT_EXCEPTION|"+$name+"|"+$_.Exception.Message+"|"+$_.InvocationInfo.PositionMessage)}
 finally{if($script:wb){try{$script:wb.Close($false)}catch{};$script:wb=$null};$xl.EnableEvents=$true;try{$xl.CutCopyMode=0}catch{};Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue}
}
function SaveGuard{$xl.Run("'$($wb.Name)'!V33GetSaveGuardMessage")}
function Mat($rg,$arr){
 $sh=$rg.Worksheet;$sh.Activate();$nr=$arr.GetLength(0);$nc=$arr.GetLength(1);$stage=$sh.Range('S100').Resize($nr,$nc);$stage.ClearFormats()
 for($i=0;$i -lt $nr;$i++){for($j=0;$j -lt $nc;$j++){
  $x=At $arr $i $j;$cell=$stage.Cells.Item($i+1,$j+1)
  if($null -eq $x){$cell.ClearContents()}elseif($x -is [string]){$cell.NumberFormat='@';$cell.Value2=[string]$x}else{$cell.Value2=[double]$x}
  if($null -ne $x -and (($x -is [string] -and $cell.Value2 -cne $x) -or ($x -isnot [string] -and -not (Near $cell.Value2 $x)))){throw 'native paste source failed'}
 }}
 $stage.Copy();$rg.PasteSpecial(-4163);$xl.CutCopyMode=0;$stage.Clear()
}
function At($arr,$r,$c){$arr.GetValue(($arr.GetLowerBound(0)+$r),($arr.GetLowerBound(1)+$c))}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 Log 'excel' @{version=$xl.Version;build=$xl.Build}

 # Check the actual no-edit open before setting Calculation, which can itself mark the file changed.
 $script:wb=$xl.Workbooks.Open($path,0,$false)
 $script:case='open without edits'
 Test 'fresh workbook opens clean' ([bool]$wb.Saved) @{saved=$wb.Saved;forceFull=$wb.ForceFullCalculation}
 $wb.Close($false);$script:wb=$null
 OpenCase 'edit save status' {
  $s=M 1;Put $s 'I2' 'normal edit'
  Test 'real edit becomes unsaved' (-not $wb.Saved) @{saved=$wb.Saved}
  $wb.Save();Test 'save completes' ([bool]$wb.Saved) @{saved=$wb.Saved}
  $file=$wb.FullName;$wb.Close($false);$script:wb=$xl.Workbooks.Open($file,0,$false)
  Test 'reopen remains clean with recorded edit' ($wb.Saved -and (V (M 1) 'I2') -ceq 'normal edit') @{saved=$wb.Saved;memo=V (M 1) 'I2'}
 }
 OpenCase 'normal direct input and manual exclusion in all months' {
  $n=0;$z=Ledger;$name=V $z 'A2';$cfg=Cfg
  foreach($m in 1..12){
   $s=M $m;T $s 2 360 1200;Put $s 'I2' "audit-$m";Put $s 'J2' $name;Put $s 'K2' (100*$m);$s.Range('E2').ClearFormats();Put $s 'E2' (1.5/24);Calc
   Test "month-$m" ((Near (V $s 'F2') (3.5/24)) -and (Near (V $s 'E2') (1.5/24)) -and (Near (V $s 'G2') 1) -and (Near (V $s 'H2') 1) -and $s.Range('E2').NumberFormat -eq 'hh:mm' -and $s.Range('E2').Validation.ShowError) @{hours=(V $s 'F2');exclusion=(V $s 'E2');format=$s.Range('E2').NumberFormat}
   $n+=100*$m
  }
  Calc;Test 'ledger sum all 12 months' (Near (V $z 'O2') $n) @{expected=$n;actual=(V $z 'O2')}
  $wb.Save();$file=$wb.FullName;$wb.Close($false);$script:wb=$xl.Workbooks.Open($file,0,$false);Calc;Test 'normal ledger persists' (Near (V (Ledger) 'O2') $n) @{expected=$n;actual=(V (Ledger) 'O2')}
 }
 OpenCase 'safe native cross-month copy values' {
  $a=M 1;$b=M 2;T $a 2 360 1200;T $b 2 420 1200;$a.Activate();$a.Range('C2:E2').Copy();$b.Activate();$b.Range('C2:E2').PasteSpecial(-4163);$xl.CutCopyMode=0;Calc
  Test 'copy preserves original and calculates target' ((Near (V $a 'F2') (4/24)) -and (Near (V $b 'F2') (4/24)) -and (Near (V $a 'C2') (6/24))) @{source=(ReadCells $a @('C2','E2','F2'));dest=(ReadCells $b @('C2','E2','F2'))}
 }
 OpenCase 'direct preset paste and quarter display four ways' {
  $cfg=Cfg;$cfg.Activate();$cfg.Range('G2:G12').Copy();$cfg.Range('B1:B11').PasteSpecial(-4163);$xl.CutCopyMode=0;Calc
  Test 'general preset applied' ((V $cfg 'B6') -eq '아니오' -and (Near (V $cfg 'B5') (23/24)) -and (V $cfg 'B10') -eq '아니오' -and (V $cfg 'B11') -eq '예') @{presets=(ReadCells $cfg @('B5','B6','B10','B11'))}
  foreach($h in '예','아니오'){foreach($meal in '예','아니오'){
   Put $cfg 'B11' $h;Put $cfg 'B10' $meal;Calc
   $nr=1+7*[int]($h -eq '예')+7*[int]($meal -eq '예')
   foreach($m in 3,6,9,12){$s=M $m;$next=$nr+2
    $ok=((V $s "L$nr") -eq '월상한시간' -and (V $s ('L'+($nr+1))) -eq '월인정시간' -and (Empty (V $s "L$next")) -and (Empty (V $s "M$next")) -and $s.Range("M$nr").NumberFormat -eq '[h]:mm')
    Test "quarter-$m-$h-$meal" $ok @{monthRow=$nr;label=(V $s "L$nr");next=(V $s "L$next");format=$s.Range("M$nr").NumberFormat}
   }
  }}
 }
 OpenCase 'holiday duty conditional in each month' {
  $cfg=Cfg
  foreach($m in 1..12){$s=M $m;Put $s 'B2' '휴일';Put $s 'C2' (9/24);Put $s 'D2' (18/24);Calc}
  foreach($duty in '예','아니오'){Put $cfg 'B6' $duty;Calc
   foreach($m in 1..12){$s=M $m;$r=if($m -eq 2){34}elseif($m -in 4,6,9,11){35}else{36};$ex=if($duty -eq '예'){(V $s "E$r") -eq '휴근' -and (Near (V $s "F$r") 1) -and (Near (V $s 'F2') 0)}else{(Empty (V $s "E$r")) -and (Empty (V $s "F$r")) -and (Near (V $s 'F2') (8/24))};Test "duty-$m-$duty" $ex @{label=(V $s "E$r");count=(V $s "F$r");daily=(V $s 'F2')}
   }
  }
 }
 OpenCase 'ledger sort single edit and reopen bulk paste' {
  $z=Ledger;Put $z 'B2' 111;Put $z 'B3' 222
  $t=$z.ListObjects.Item('V33Ledger');$t.Sort.SortFields.Clear();$t.Sort.SortFields.Add($t.ListColumns.Item(1).DataBodyRange,0,2)|Out-Null;$t.Sort.Header=1;$t.Sort.Apply();Calc;$name=V $z 'A2';Put $z 'B2' 1234;Calc
  Test 'single-cell edit after sort' ((V $z 'A2') -eq $name -and (Near (V $z 'B2') 1234)) @{name=$name;after=(ReadCells $z @('A2','B2'))}
  $wb.Save();$file=$wb.FullName;$wb.Close($false);$script:wb=$xl.Workbooks.Open($file,0,$false);$z=Ledger;Calc
  $arr=New-Object 'object[,]' 1,2;$arr[0,0]=4321.0;$arr[0,1]=8765.0;Mat ($z.Range('B2:C2')) $arr;Calc
  Test 'batch paste after reopening sorted table' ((V $z 'A2') -eq $name -and (Near (V $z 'B2') 4321) -and (Near (V $z 'C2') 8765)) @{name=$name;after=(ReadCells $z @('A2','B2','C2'))}
 }
 OpenCase 'case-only vendor rename and unused single removal' {
  $z=Ledger;$s=M 1;Put $z 'A9' 'AuditCafe';Put $s 'J2' 'AuditCafe';Put $s 'K2' 1234;Put $z 'A9' 'AUDITCAFE';Calc
  Test 'case-only name change synchronizes displayed history' ((V $s 'J2') -ceq 'AUDITCAFE' -and (Near (V $z 'O9') 1234)) @{vendor=(V $z 'A9');history=(V $s 'J2');amount=(V $z 'O9')}
  Put $z 'A10' 'unused';$z.Range('A10').ClearContents();Calc;Test 'single empty unused deletion' (Empty (V $z 'A10')) @{remaining=(V $z 'A10')}
 }
 OpenCase 'February reserve across edits/year reset' {
  $s=M 2
  function ReserveCheck($label){
   $b=$s.Range('B30');$j=$s.Range('J30');$bv=$null;$jv=$null;try{$bv=$b.Validation.Type}catch{};try{$jv=$j.Validation.Type}catch{}
   Test $label ((Empty (V $s 'A30')) -and $s.Range('E30').Text -eq '' -and $s.Range('G30').Text -eq '' -and $b.Borders.Item(9).LineStyle -eq -4142 -and $null -eq $bv -and $null -eq $jv) @{date=V $s 'A30';text=$s.Range('E30').Text;border=$b.Borders.Item(9).LineStyle;validation=$bv}
  }
  ReserveCheck 'initial nonleap row blank'
  T $s 2 360 1200;ReserveCheck 'ordinary February entry'
  $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;Calc
  Test 'leap row restored' ((V $s 'A30') -gt 0 -and $s.Range('B30').Validation.Type -eq 3 -and $s.Range('J30').Validation.Type -eq 3 -and $s.Range('F30').NumberFormat -eq $s.Range('F29').NumberFormat) @{date=V $s 'A30'}
  T $s 30 360 1200;Test 'leap calculation' (Near (V $s 'F30') (4/24)) @{hours=V $s 'F30'}
  $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null;Calc;ReserveCheck 'nonleap restored'
  Put $s 'C30' (6/24);Test 'invalid input on reserved day rejected' (Empty (V $s 'C30')) @{value=V $s 'C30'}
 }
 OpenCase 'literal memo rollback' {
  $s=M 1;T $s 2 420 1200
  $s.Range('I2').Formula="'001";$s.Range('I3').Formula="'=1+1";$s.Range('I4').Formula="'000123";$s.Range('I5').Formula="'1/2";Calc
  $before=ReadCells $s @('I2','I3','I4','I5');Put $s 'C2' 'incorrect time';Calc;$after=ReadCells $s @('I2','I3','I4','I5')
  Test 'invalid input rollback retains literal memo text and type' ((ConvertTo-Json $before -Compress -Depth 5) -ceq (ConvertTo-Json $after -Compress -Depth 5)) @{before=$before;after=$after}
  $wb.Save();Log 'saved' @{saved=$wb.Saved;guard=(SaveGuard)}
 }
 OpenCase 'literal vendor rollback' {
  $z=Ledger;$s=M 1;$z.Range('A9').Formula="'=1+1";$z.Range('A10').Formula="'001";Calc
  $before=ReadCells $z @('A9','A10');Put $z 'B9' -1;Calc;$after=ReadCells $z @('A9','A10')
  Test 'ledger rollback retains literal vendor names/types' ((ConvertTo-Json $before -Compress -Depth 5) -ceq (ConvertTo-Json $after -Compress -Depth 5)) @{before=$before;after=$after}
 }
 OpenCase 'whole ledger sort then compound valid paste' {
  $z=Ledger;Put $z 'B2' 111;Put $z 'B3' 222;Calc
  $t=$z.ListObjects.Item('V33Ledger');$t.Sort.SortFields.Clear();$t.Sort.SortFields.Add($t.ListColumns.Item(1).DataBodyRange,0,2)|Out-Null;$t.Sort.Header=1;$t.Sort.Apply();Calc
  $name=V $z 'A2';$arr=New-Object 'object[,]' 1,2;$arr[0,0]=9000.0;$arr[0,1]=8000.0;Mat ($z.Range('B2:C2')) $arr;Calc
  $row=0;for($i=2;$i -le 30;$i++){if((V $z "A$i") -ceq $name){$row=$i}}
  $actual=if($row -gt 0){ReadCells $z @("A$row","B$row","C$row")}else{@{}}
  Test 'valid compound paste after sort accepted' ($row -gt 0 -and (Near (V $z "B$row") 9000) -and (Near (V $z "C$row") 8000)) @{name=$name;row=$row;values=$actual;top=(V $z 'A2')}
 }
 OpenCase 'delete two unused vendors together' {
  $z=Ledger;Put $z 'A9' 'Audit-unused-I';Put $z 'A10' 'Audit-unused-II';$z.Range('A9:A10').ClearContents();Calc
  Test 'batch deletion of two unused vendors' ((Empty (V $z 'A9')) -and (Empty (V $z 'A10'))) @{values=(ReadCells $z @('A9','A10'))}
 }
 OpenCase 'reset failure preserves memo literal data' {
  $s=M 1;$z=Ledger;$cfg=Cfg
  $s.Range('I2').Formula="'001";$s.Range('I3').Formula="'=1+1";$z.Range('Q2').Formula="'0007";Calc
  $before=@{month=(ReadCells $s @('I2','I3'));ledger=(ReadCells $z @('Q2'))}
  $ok=$xl.Run("'$($wb.Name)'!V33TestRollback",2028,3);Calc
  $after=@{month=(ReadCells $s @('I2','I3'));ledger=(ReadCells $z @('Q2'))}
  Test 'rollback preserves literal note values and types' ($ok -and (ConvertTo-Json $before -Compress -Depth 5) -ceq (ConvertTo-Json $after -Compress -Depth 5)) @{rollback=$ok;before=$before;after=$after;year=(V $cfg 'B1')}
 }
 OpenCase 'batch deletion with used vendor rejects entire request' {
  $z=Ledger;$s=M 1;Put $z 'A9' 'unused';Put $z 'A10' 'used';Put $s 'J2' 'used';Put $s 'K2' 1234
  $z.Range('A9:A10').ClearContents();Calc
  Test 'used and unused names retained' ((V $z 'A9') -ceq 'unused' -and (V $z 'A10') -ceq 'used' -and (Near (V $z 'O10') 1234)) @{A9=V $z 'A9';A10=V $z 'A10';O10=V $z 'O10'}
 }
 OpenCase 'invalid composite paste restores literal memo in target' {
  $s=M 1;T $s 2 420 1200
  $s.Range('I2').Formula="'001";$s.Range('I3').Formula="'=1+1"
  $arr=New-Object 'object[,]' 2,3;$arr[0,0]='different';$arr[0,1]='unknown vendor';$arr[0,2]=1.0;$arr[1,0]='different too'
  Mat ($s.Range('I2:K3')) $arr;Calc
  Test 'literal memo and cells restored' ((V $s 'I2') -ceq '001' -and (V $s 'I3') -ceq '=1+1' -and -not $s.Range('I3').HasFormula -and (Empty (V $s 'K2'))) (ReadCells $s @('I2','I3','J2','K2'))
 }
 OpenCase 'ledger invalid input preserves Q notes' {
  $z=Ledger;$z.Range('Q2').Formula="'0007";$z.Range('Q3').Formula="'=1+1"
  $before=ReadCells $z @('Q2','Q3');Put $z 'B2' -10;Calc;$after=ReadCells $z @('Q2','Q3')
  Test 'ledger Q notes remain exact' ((ConvertTo-Json $before -Compress -Depth 5) -ceq (ConvertTo-Json $after -Compress -Depth 5)) @{before=$before;after=$after}
 }
 OpenCase 'quarter trailing cells are truly unused' {
  foreach($m in 3,6,9,12){$s=M $m;foreach($a in 'L17','L18','M17','M18'){Test "$m-$a" ((Empty (V $s $a)) -and -not $s.Range($a).HasFormula) @{value=V $s $a}}}
  $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
  foreach($m in 3,6,9,12){$s=M $m;foreach($a in 'L17','L18','M17','M18'){Test "reset-$m-$a" ((Empty (V $s $a)) -and -not $s.Range($a).HasFormula) @{value=V $s $a}}}
 }
 Write-Host "INDEPENDENT_RESULT PASS=$script:PASS FAIL=$script:FAIL EXCEPTION=$script:EX"
 if($script:FAIL -or $script:EX){throw 'Polish regression failed'}
}finally{if($wb){$wb.Close($false)};if($xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $path).Hash -ine $Digest){throw 'Release binary was modified'}
Write-Host "AUDITED_SHA256=$Digest"