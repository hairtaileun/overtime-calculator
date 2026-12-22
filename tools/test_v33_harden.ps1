#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=$null;$wb=$null;$script:good=0;$script:bad=0
function Check($ok,[string]$label,[string]$details=''){if($ok){$script:good++;Write-Host "HARDEN_PASS|$script:case|$label|$details"}else{$script:bad++;Write-Host "HARDEN_FAIL|$script:case|$label|$details"}}
function Near($v,[double]$e,[string]$label){Check (($v -is [double] -or $v -is [int]) -and [math]::Abs([double]$v-$e) -lt 1e-7) $label "actual=$v expected=$e"}
function SetV($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function Calc{$xl.CalculateFullRebuild()}
function Month([int]$m){$wb.Worksheets.Item("$($m)월")}
function Setup($s,$r=2){SetV $s "B$r" '평일';SetV $s "C$r" (7/24);SetV $s "D$r" (20/24);Calc}
function Empty($s,$a){$null -eq $s.Range($a).Value2 -or $s.Range($a).Value2 -ceq ''}
function CaseRun([string]$name,[scriptblock]$body){
 $script:case=$name;Write-Host "HARDEN_BEGIN|$name"
 $copy=Join-Path (Split-Path $path) "test-$([guid]::NewGuid()).xlsm";Copy-Item -LiteralPath $path -Destination $copy
 try{$script:wb=$xl.Workbooks.Open($copy,0,$false);$xl.EnableEvents=$true;$xl.Calculation=-4105;& $body}
 catch{$script:bad++;Write-Host "HARDEN_EXCEPTION|$name|$($_.Exception.Message)|$($_.InvocationInfo.PositionMessage)"}
 finally{if($null -ne $script:wb){try{$script:wb.Close($false)}catch{};$script:wb=$null};$xl.EnableEvents=$true;try{$xl.CutCopyMode=0}catch{};Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue}
}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 CaseRun 'release and normal calculation' {
  Check ($wb.Worksheets.Count -eq 14) 'sheet count'
  foreach($m in 1..12){$s=Month $m;Check (-not $s.AutoFilterMode) "$m no filter";Check ($s.Range('C2').Validation.ShowError) "$m native validation";Check ($s.Range('C2').NumberFormat -eq 'hh:mm') "$m time format";Check ($s.Range('C2').Borders.Item(7).LineStyle -eq 1) "$m grid";Setup $s;Near $s.Range('F2').Value2 (3/24) "$m daily";Near $s.Range('G2').Value2 1 "$m morning";Near $s.Range('H2').Value2 1 "$m evening"}
 }
 CaseRun 'cut attendance and preserve after save' {
  $s=Month 1;Setup $s 2;Setup $s 3;SetV $s 'C3' (6/24);Calc
  $s.Range('C2').Cut($s.Range('C3'));Calc
  Check (Empty $s 'C2') 'source empty';Near $s.Range('F2').Value2 0 'source clears';Near $s.Range('F3').Value2 (3/24) 'destination correct'
  SetV $s 'C2' (6/24);Calc;Near $s.Range('F2').Value2 (4/24) 'reentry correct';Near $s.Range('M2').Value2 (7/24) 'monthly total'
  $tmp=$wb.FullName;$wb.Save();Check $wb.Saved 'normal save';$wb.Close($false);$script:wb=$xl.Workbooks.Open($tmp,0,$false);$s=Month 1;Calc;Near $s.Range('M2').Value2 (7/24) 'reopen total'
 }
 CaseRun 'cut meal usage and holiday duty references' {
  $s=Month 1;$z=$wb.Worksheets.Item('급량');$a=[string]$z.Range('A2').Value2
  SetV $s 'J2' $a;SetV $s 'K2' 1000;Calc;Near $z.Range('O2').Value2 1000 'initial amount'
  $s.Range('J2:K2').Cut($s.Range('J3:K3'));Calc;Near $z.Range('O2').Value2 1000 'cut amount';Check ((Empty $s 'J2') -and $s.Range('J3').Value2 -eq $a) 'cut destination'
  SetV $s 'B2' '휴일';SetV $s 'B3' '휴일';SetV $s 'C2' (7/24);Calc;Near $s.Range('F36').Value2 1 'duty count before cut';$s.Range('C2').Cut($s.Range('C3'));Calc;Near $s.Range('F36').Value2 1 'duty count after cut'
 }
 CaseRun 'cut exclusion invalid and restore' {
  $s=Month 1;Setup $s 2;Setup $s 3;SetV $s 'E2' (1.5/24);Calc
  $s.Range('E2').Cut($s.Range('E3'));Calc;Near $s.Range('E2').Value2 (1.5/24) 'source excluded restored';Near $s.Range('E3').Value2 (1/24) 'destination restored';Near $s.Range('F2').Value2 (2.5/24) 'original computation'
 }
 CaseRun 'formatted paste and rejection' {
  $s=Month 1;Setup $s 2;$x=$s.Range('S100:T100');$x.ClearFormats();$s.Range('S100').Value2=(6/24);$s.Range('T100').Value2='invalid';$x.NumberFormat='0.0000';$x.Interior.Color=65535
  $x.Copy($s.Range('C2:D2'));Calc;Near $s.Range('C2').Value2 (7/24) 'compound invalid restore';Near $s.Range('D2').Value2 (20/24) 'second restore'
  Check ($s.Range('C2').NumberFormat -eq 'hh:mm' -and $s.Range('D2').NumberFormat -eq 'hh:mm') 'minute format';Check ($s.Range('C2').Validation.ShowError) 'native validation';Check ($s.Range('C2').Borders.Item(7).LineStyle -eq 1) 'normal border'
  $s.Range('T100').Value2=(20/24);$x.Copy($s.Range('C2:D2'));Calc;Near $s.Range('F2').Value2 (4/24) 'valid paste calculation';Check ($s.Range('C2').NumberFormat -eq 'hh:mm' -and $s.Range('C2').Validation.ShowError) 'format and validation after valid paste'
 }
 CaseRun 'formula inputs rejected' {
  $s=Month 1;Setup $s 2;SetV $s 'S100' (6/24);$s.Range('C2').Formula2='=S100';Calc;Near $s.Range('C2').Value2 (7/24) 'formula start rejected';Check (-not $s.Range('C2').HasFormula) 'literal start retained'
  $z=$wb.Worksheets.Item('급량');SetV $z 'S100' 'new vendor';$z.Range('A10').NumberFormat='0';$z.Range('A10').Formula2='=S100';Calc;Check (Empty $z 'A10') 'formula vendor rejected'
  $cfg=$wb.Worksheets.Item('설정');$cfg.Range('B2').Formula='=8';Calc;Check (-not $cfg.Range('B2').HasFormula) 'formula setting rejected'
 }
 CaseRun 'vendor options and whitespace' {
  $z=$wb.Worksheets.Item('급량');SetV $z 'A12' 'new vendor';Calc
  $rng=$wb.Names.Item('V33VendorOptions').RefersToRange;$count=0;foreach($c in $rng.Cells){if(-not $c.Value2){$count++}};Check ($count -eq 0) 'no blank option'
  SetV $z 'A13' ([string][char]9);Check (Empty $z 'A13') 'tab rejected'
  SetV $z 'A14' ([string][char]0x3000);Check (Empty $z 'A14') 'wide whitespace rejected'
  $a=[string]$z.Range('A2').Value2;SetV $z 'A15' ($a+' ');Check (Empty $z 'A15') 'duplicate after trim rejected'
  SetV $z 'A15' '  trimmed  ';Check ($z.Range('A15').Value2 -ceq 'trimmed') 'new name normalized'
 }
 CaseRun 'whole won and disabled quarter' {
  $s=Month 1;$z=$wb.Worksheets.Item('급량');$cfg=$wb.Worksheets.Item('설정');SetV $s 'J2' ([string]$z.Range('A2').Value2);SetV $s 'K2' 1000;SetV $s 'K2' 1000.4;Near $s.Range('K2').Value2 1000 'fraction rejected';SetV $z 'B2' 2000;SetV $z 'B2' 2000.8;Near $z.Range('B2').Value2 2000 'budget fraction rejected'
  $xl.EnableEvents=$false;$cfg.Range('B8').Formula='=NA()';$cfg.Range('B9').Formula='=NA()';Calc;$xl.EnableEvents=$true
  SetV $cfg 'B5' (23/24);Calc;Near $cfg.Range('B5').Value2 (23/24) 'unrelated setting editable';SetV $cfg 'B11' '예';Check ($cfg.Range('B11').Value2 -eq '아니오') 'invalid cap activation rejected'
 }
 CaseRun 'date-only sort guard and save' {
  $s=Month 1;Setup $s 2;Setup $s 3;SetV $s 'C3' (6/24);$d=$s.Range('A2').Value2
  $s.Range('A2:A32').Sort($s.Range('A2'),2,[Type]::Missing,[Type]::Missing,1,[Type]::Missing,1,2)|Out-Null;Calc
  $s.Activate();$s.Range('C4').Select()
  $wb.Save();Calc;Check ($s.Range('A2').Value2 -eq $d) 'date order restored before save';Near $s.Range('C2').Value2 (7/24) 'date record kept';Near $s.Range('C3').Value2 (6/24) 'other record kept'
 }
 CaseRun 'row delete cannot save damaged layout' {
  $s=Month 1;Setup $s 2;$wb.Save();$tmp=$wb.FullName;$wb.Close($false);$script:wb=$null;$prev=(Get-FileHash -LiteralPath $tmp).Hash
  $script:wb=$xl.Workbooks.Open($tmp,0,$false);$s=Month 1;$s.Rows.Item(2).Delete();Calc;$wb.Save();Check (-not $wb.Saved) 'save blocked';$wb.Close($false);$script:wb=$null;Check ((Get-FileHash -LiteralPath $tmp).Hash -eq $prev) 'damaged row deletion not persisted'
 }
 CaseRun 'row insert cannot save damaged layout' {
  $s=Month 1;Setup $s 2;$wb.Save();$tmp=$wb.FullName;$wb.Close($false);$script:wb=$null;$prev=(Get-FileHash -LiteralPath $tmp).Hash
  $script:wb=$xl.Workbooks.Open($tmp,0,$false);$s=Month 1;$s.Rows.Item(3).Insert();Calc;$wb.Save();Check (-not $wb.Saved) 'save blocked';$wb.Close($false);$script:wb=$null;Check ((Get-FileHash -LiteralPath $tmp).Hash -eq $prev) 'damaged row insertion not persisted'
 }
 CaseRun 'cell deletion and reinput' {
  $s=Month 1;Setup $s 2;Setup $s 3;SetV $s 'C3' (6/24);$s.Range('C2').Delete(-4162);Calc;SetV $s 'C2' (7/24);SetV $s 'D2' (20/24);Calc;Near $s.Range('F2').Value2 (3/24) 'normal entry after deletion';Check ([string]$s.Range('F2').Formula2 -notmatch '#REF!') 'no damaged reference'
 }
 CaseRun 'literal error text is not a broken reference' {
  $s=Month 1;$z=$wb.Worksheets.Item('급량');Setup $s 2;SetV $s 'I2' '확인 메모 #REF!';SetV $z 'Q2' '참고 #REF!';$s.Range('S100').Formula2='="문자열 #REF!"'
  $wb.Save();Check $wb.Saved 'literal error text can save';Check ($s.Range('I2').Value2 -eq '확인 메모 #REF!') 'note preserved'
  $s.Range('S101').Formula2='=SUM(#REF!)';$wb.Save();Check (-not $wb.Saved) 'real broken formula blocks save'
 }
 CaseRun 'regen 12 rollback checkpoints and saved configuration' {
  $cfg=$wb.Worksheets.Item('설정');$z=$wb.Worksheets.Item('급량');SetV $cfg 'B10' '예';SetV $cfg 'B11' '예';$a=[string]$z.Range('A2').Value2
  foreach($m in 1..12){$s=Month $m;Setup $s 2;SetV $s 'I2' "month-$m";SetV $s 'J2' $a;SetV $s 'K2' (100*$m)};Calc
  foreach($i in 1..12){$ok=$xl.Run("'$($wb.Name)'!V33TestRollback",2028,$i);Calc;Check $ok "checkpoint $i";Near $z.Range('O2').Value2 7800 "checkpoint $i ledger";foreach($m in 1..12){$s=Month $m;Check ($s.Range('I2').Value2 -eq "month-$m" -and $s.Range('K2').Value2 -eq (100*$m)) "checkpoint $i month $m"}}
  $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;Calc;Near $cfg.Range('B1').Value2 2028 'approved regen';Near $z.Range('O2').Value2 0 'ledger cleared';$s=Month 2;Check ($s.Range('A30').Value2 -gt 0) 'leap date';Setup $s 30;Near $s.Range('F30').Value2 (3/24) 'leap day computes'
 }
 Write-Host "HARDEN_RESULT=$script:good FAIL=$script:bad"
 if($script:bad -ne 0){throw "$script:bad hardening checks failed"}
}finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'candidate changed'}
