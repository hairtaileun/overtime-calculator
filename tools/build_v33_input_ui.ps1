#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ine '2d3366ef6584be03a2dfc3887599b4fb82ed0b41b8057ab9c82d33baab705091'){throw 'Unexpected source digest'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'};Copy-Item -LiteralPath $src -Destination $dst
function LastRow([int]$m){if($m -eq 2){return 30};if($m -in 4,6,9,11){return 31};return 32}
function DelProc($mod,[string]$p){$st=$mod.ProcStartLine($p,0);$ct=$mod.ProcCountLines($p,0);$mod.DeleteLines($st,$ct)}
function VbaString([string]$s){return '"'+$s.Replace('"','""')+'"'}
function RGB([int]$r,[int]$g,[int]$b){return $r+256*$g+65536*$b}
function DV($range,[int]$type,$a,$b,[string]$message,[bool]$blank=$true){
 Write-Host ("DV "+$range.Worksheet.Name+" "+$range.Address()+" type "+$type);$dv=$range.Validation;$dv.Delete()
 if($type -eq 7 -or $type -eq 3){$dv.Add($type,1,1,$a)}else{$dv.Add($type,1,1,$a,$b)}
 $dv.IgnoreBlank=$blank;$dv.ShowInput=$false;$dv.InputTitle='';$dv.InputMessage='';$dv.ShowError=$true;$dv.ErrorTitle='입력 오류';$dv.ErrorMessage=$message
}
function ErrorCF($range,[string]$formula){$fc=$range.FormatConditions.Add(2,[Type]::Missing,$formula);$fc.Interior.Color=(RGB 252 228 225);$fc.Font.Color=(RGB 153 32 32);$fc.SetFirstPriority();$fc.StopIfTrue=$true}
function Guard([int]$r,[int]$m){
 $a='A'+$r;$b='B'+$r;$c='C'+$r;$d='D'+$r;$e='E'+$r
 return ('OR({0}="",COUNT({0})<>1,{0}<>INT({0}),YEAR({0})<>V33GeneratedYear,MONTH({0})<>{5},AND({1}<>"평일",{1}<>"휴일"),AND({2}<>"",OR(COUNT({2})<>1,{2}<0,{2}>=1,ABS({2}*1440-ROUND({2}*1440,0))>=0.0000001)),AND({3}<>"",OR(COUNT({3})<>1,{3}<0,{3}>=1,ABS({3}*1440-ROUND({3}*1440,0))>=0.0000001)),AND({2}<>"",{3}<>"",{3}<={2}),COUNT({4})<>1,{4}<0,{4}>=1,ABS({4}*1440-ROUND({4}*1440,0))>=0.0000001)' -f $a,$b,$c,$d,$e,$m)
}
function Flip([string]$f){return $f.Replace('설정!$B$6="예"','설정!$B$6="아니오"').Replace('설정!$B$6<>"아니오"','설정!$B$6<>"예"')}
$xl=$null;$wb=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$security=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false;$xl.Calculation=-4135
 $cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량');$active=$wb.ActiveSheet.Name
 Write-Host 'settings start'
 $cfg.Range('A6').Value2='휴일근무수당';$cfg.Range('B6').Value2='아니오'
 foreach($a in 'E16','H16'){$cfg.Range($a).Value2='휴일근무수당'}
 $cfg.Range('F16').Value2='예';$cfg.Range('I16').Value2='아니오';$cfg.Range('K16').Value2='휴일근무수당을 받으면 예, 휴일초근으로 인정받으면 아니오'
 $cfg.Range('B2:B3').NumberFormat='0'
 $cfg.Range('B12').Formula='=IFERROR(IF(AND(COUNT(B1,B2,B4,B5,B15)=5,B1=V33GeneratedYear,B15=V33GeneratedYear,B1=INT(B1),B1>=1901,B1<=9998,B2>=0,B2<=24,B2=INT(B2),B4>=0,B4<B5,B5<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001,OR(B6="예",B6="아니오")),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('B14').Formula='=IFERROR(IF(AND(COUNT(B3)=1,B3>=0,B3<=744,B3=INT(B3),IF(B11="아니오",TRUE,IF(B11="예",AND(COUNT(B8)=1,B8>=0,B8<=2208),FALSE))),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('E8').Value2='B2·B3은 정수 시간, B8은 시간 수치, B4·B5는 hh:mm, B6은 휴일근무수당 여부입니다.'
 $cfg.Range('E18').Value2='2. 각 월 C열 출근·D열 퇴근은 hh:mm으로 입력합니다(초 제외). 같은 날짜 기준이며 자정 경과는 계산하지 않습니다.'
 $cfg.Range('E20').Value2='F열 일일초과: 인정시간 범위 내 평일은 9시간과 제외시간을 차감, 휴일근무수당 아니오이면 휴일은 제외시간만 차감합니다.'
 $cfg.Range('E22').Value2='B6 휴일근무수당이 예이면 휴일 초근은 0이며 출근시간을 입력한 휴일은 휴근 건수로 집계합니다.'
 $cfg.Range('E26').Value2='3. 급량: 평일 출근 07:59까지, 퇴근 19:01부터 각 1개. 휴일근무수당 아니오이면 인정시간 1:01 이상 1개입니다.'
 $cfg.Range('E29').Value2='4. 월별 인정·미달·초과를 확인합니다. 3·6·9·12월 분기 계산셀은 해당 분기상한 적용이 예일 때만 표시됩니다.'
 $cfg.Range('E31').Value2='잘못된 입력은 오류창에서 안내하며 복사·붙여넣기 오류는 변경 전 기록으로 복원합니다. 급량은 사용처를 먼저 선택하세요.'
 DV $cfg.Range('B1') 1 1901 9998 '1901~9998의 정수 연도를 입력하세요.' $false
 DV $cfg.Range('B2') 1 0 24 '0~24 정수 시간으로 입력하세요.' $false
 DV $cfg.Range('B3') 1 0 744 '0~744 정수 시간으로 입력하세요.' $false
 DV $cfg.Range('B4') 7 '=IFERROR(AND(COUNT(B4)=1,B4>=0,B4<B5,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),FALSE)' $null '종료시간보다 이른 HH:MM 시작시간을 입력하세요.' $false
 DV $cfg.Range('B5') 7 '=IFERROR(AND(COUNT(B5)=1,B5>B4,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),FALSE)' $null '시작시간보다 늦은 HH:MM 종료시간을 입력하세요.' $false
 foreach($a in 'B6','B10:B11','F16','I16'){DV $cfg.Range($a) 3 '예,아니오' $null '예 또는 아니오를 선택하세요.' $false}
 foreach($a in 'B7','B9'){DV $cfg.Range($a) 1 0 2147483647 '0 이상의 정수를 입력하세요.' $false}
 DV $cfg.Range('B8') 2 0 2208 '0~2208 시간 수치를 입력하세요.' $false
 Write-Host 'settings complete'
 # Existing ledger is a genuine table. Preserve O/P (usage/balance), unlike monthly diagnostic columns.
 $led.Range('A2:N30').Interior.Pattern=-4142;$led.Range('Q2:Q30').Interior.Pattern=-4142
 DV $led.Range('B2:N30') 7 '=IFERROR(OR(B2="",AND($A2<>"",COUNT(B2)=1,B2>=0)),FALSE)' $null '사용처를 먼저 등록하고 0 이상의 금액을 입력하세요.'
 $lines=[Collections.Generic.List[string]]::new();$lines.Add('Public Sub V33RestoreMonth(ByVal sh As Worksheet, ByVal m As Long, ByVal lastRow As Long)')
 for($m=1;$m -le 12;$m++){
  Write-Host ('month '+$m);$sh=$wb.Worksheets.Item($m.ToString()+'월');$last=LastRow $m;$sum=$last+1
  $sh.Range('A2:K'+$last).FormatConditions.Delete()
  $sh.Range('N1:O'+($sum+3)).Clear();$sh.Range('N:O').ColumnWidth=8.43
  # Remove white fills that conceal Excel's default gridlines, preserve header and calculated shading.
  foreach($a in @(('A2:E'+$last),('I2:K'+$last))){$sh.Range($a).Interior.Pattern=-4142}
  $holiday=$sh.Range('A2:B'+$last).FormatConditions.Add(2,[Type]::Missing,'=$B2="휴일"');$holiday.Interior.Color=(RGB 249 235 235);$holiday.Font.Color=(RGB 146 50 50)
  $sh.Range('D'+$sum+':D'+($sum+3)).Clear()
  $labels=@('발생초근','상한미달','상한초과','휴근')
  for($r=0;$r -lt 4;$r++){$sh.Range('E'+($sum+$r)).Value2=$labels[$r];$sh.Range('E'+($sum+$r)).HorizontalAlignment=-4152}
  $sh.Range('J'+$sum+':K'+[Math]::Max(($sum+10),$sh.UsedRange.Rows.Count+$sh.UsedRange.Row-1)).Borders.LineStyle=-4142
  $sh.Range('J'+$sum+':K'+($sum+10)).Interior.Pattern=-4142
  $sh.Range('C2:E'+$last).NumberFormat='hh:mm'
  DV $sh.Range('B2:B'+$last) 3 '평일,휴일' $null '평일 또는 휴일을 선택하세요.' $false
  DV $sh.Range('C2:C'+$last) 7 '=IFERROR(OR(C2="",AND($A2<>"",COUNT(C2)=1,C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001,OR(D2="",D2>C2))),FALSE)' $null '출근시간은 HH:MM이며 퇴근보다 빨라야 합니다.'
  DV $sh.Range('D2:D'+$last) 7 '=IFERROR(OR(D2="",AND($A2<>"",COUNT(D2)=1,D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001,OR(C2="",D2>C2))),FALSE)' $null '퇴근시간은 HH:MM이며 출근보다 늦어야 합니다.'
  DV $sh.Range('E2:E'+$last) 7 '=IFERROR(AND($A2<>"",COUNT(E2)=1,E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),FALSE)' $null '제외시간은 00:00~23:59의 HH:MM으로 입력하세요.' $false
  DV $sh.Range('J2:J'+$last) 3 '=V33VendorOptions' $null '등록된 급량 사용처를 선택하세요.'
  DV $sh.Range('K2:K'+$last) 7 '=IFERROR(OR(K2="",AND($A2<>"",$J2<>"",COUNT(K2)=1,K2>=0)),FALSE)' $null '사용처를 먼저 선택하고 0 이상의 금액을 입력하세요.'
  # Keep native formula defenses even when validation/events are bypassed.
  for($r=2;$r -le $last;$r++){
   $guard=Guard $r $m
   foreach($col in 'F','G','H'){
    $x=$sh.Range($col+$r);$f=Flip ([string]$x.Formula2)
    $needle='N'+$r+'<>""'
    if(-not $f.Contains($needle)){throw "Missing guard: $m $col $r"}
    $x.Formula2=$f.Replace($needle,$guard)
   }
  }
  # As a separate-duty count, count valid holiday rows with a recorded start; do not depend on deleted helpers.
  $a='A2:A'+$last;$b='B2:B'+$last;$c='C2:C'+$last;$d='D2:D'+$last;$e='E2:E'+$last
  $formula=('=IF(OR(설정!$B$12<>"정상",설정!$B$6<>"예"),0,SUMPRODUCT(IFERROR(({0}>0)*({0}*1={0})*(INT({0})={0})*(YEAR({0})=V33GeneratedYear)*(MONTH({0})={5})*({1}="휴일")*({2}<>"")*({2}*1={2})*({2}>=0)*({2}<1)*(ABS({2}*1440-ROUND({2}*1440,0))<0.0000001)*((({3}="")+(({3}>{2})*({3}*1={3})*({3}<1)*(ABS({3}*1440-ROUND({3}*1440,0))<0.0000001)))>0)*({4}<>"")*({4}*1={4})*({4}>=0)*({4}<1)*(ABS({4}*1440-ROUND({4}*1440,0))<0.0000001),0)))' -f $a,$b,$c,$d,$e,$m)
  $sh.Range('F'+($sum+3)).Formula2=$formula
  if($m%3 -eq 0){
   foreach($block in @(@(1,8,11),@(9,16,10))){
    $lo=$block[0];$hi=$block[1];$setting=$block[2];$cond='설정!$B$'+$setting+'="예"'
    $rng=$sh.Range('L'+$lo+':M'+$hi);$rng.Interior.Pattern=-4142;$rng.Borders.LineStyle=-4142;$rng.FormatConditions.Delete()
    for($r=$lo;$r -le $hi;$r++){
     $x=$sh.Range('L'+$r);$label=[string]$x.Value2;$x.Formula2='=IF('+ $cond +','+(VbaString $label)+',"")'
     $x=$sh.Range('M'+$r);$orig=[string]$x.Formula2;$x.Formula2='=IF('+$cond+','+$orig.Substring(1)+',"")'
    }
    $fc=$rng.FormatConditions.Add(2,[Type]::Missing,('=INDIRECT("설정!B'+$setting+'")="예"'));$fc.Interior.Color=(RGB 237 241 246)
    $total=$sh.Range('L'+($lo+4)+':M'+($lo+4));$fc=$total.FormatConditions.Add(2,[Type]::Missing,('=INDIRECT("설정!B'+$setting+'")="예"'));$fc.Interior.Color=(RGB 216 233 245);$fc.Font.Bold=$true;$fc.SetFirstPriority()
   }
  }
  # Conditional fallback highlighting only for invalid data injected around the entry stops.
  ErrorCF $sh.Range('C2:D'+$last) '=IFERROR(AND(C2<>"",OR(COUNT(C2)<>1,C2<0,C2>=1,ABS(C2*1440-ROUND(C2*1440,0))>=0.0000001,AND($C2<>"",$D2<>"",$D2<=$C2))),TRUE)' 
  ErrorCF $sh.Range('J2:K'+$last) '=IFERROR(OR(AND($K2<>"",OR($J2="",$A2="",COUNT($K2)<>1,$K2<0)),AND($J2<>"",SUMPRODUCT(--IFERROR((V33Vendors&"")=($J2&""),FALSE))<>1)),TRUE)'
  $lines.Add('    If m = '+$m+' Then')
  foreach($col in 'E','F','G','H'){$f=[string]$sh.Range($col+'2').Formula2R1C1;$lines.Add('        sh.Range("'+$col+'2:'+$col+'" & lastRow).Formula2R1C1 = '+(VbaString $f))}
  foreach($col in 'F','H'){for($r=$sum;$r -le $sum+3;$r++){$x=$sh.Range($col+$r);if($x.HasFormula){$lines.Add('        sh.Range("'+$col+$r+'").Formula2 = '+(VbaString ([string]$x.Formula2)))} }}
  for($r=1;$r -le $(if($m%3 -eq 0){18}else{2});$r++){
   foreach($col in 'L','M'){$x=$sh.Range($col+$r);if($x.HasFormula){$lines.Add('        sh.Range("'+$col+$r+'").Formula2 = '+(VbaString ([string]$x.Formula2)))}}
  }
  $lines.Add('    End If')
 }
 $lines.Add('End Sub')
 # Existing VBA remains authoritative for events, table expansion, and transactional reset.
 $mod=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $code=Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_input_events.bas')
 # Replace only prior integrity routines, keep legacy calendar/day-type routines and Open/Activate handlers.
 foreach($p in 'V33Text','V33Same','V33NameValid','V33CaptureVendors','V33CaptureMonths','V33CaptureMonth','Workbook_SheetChange','V33UpdateVendors','V33RestoreLedger'){DelProc $mod $p}
 # Existing declarations are kept, add just the new one.
 $mod.InsertLines($mod.CountOfDeclarationLines+1,'Private v33CfgState As Variant')
 $split=$code.IndexOf('Private Function V33Text');$mod.AddFromString($code.Substring($split))
 $mod.InsertLines($mod.ProcBodyLine('Workbook_Open',0)+1,'    V33CaptureSettings')
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 foreach($p in 'V33GeneratedYearValue','V33LedgerLast','V33SetLedgerFormula','RegenerateAllMonthB','V33RequestReset','V33ApplyReset','V33TestRollback','V33RestoreMonth'){DelProc $mod $p}
 # VBA lines have a 1023-character cap: split long string expressions at safe literal boundaries.
 $canon=[Collections.Generic.List[string]]::new()
 foreach($line in $lines){
  if($line.Length -le 950){$canon.Add($line);continue}
  $q=$line.IndexOf(' = "')
  if($q -lt 0){throw 'Cannot split VBA line'}
  $prefix=$line.Substring(0,$q+3);$literal=$line.Substring($q+4,$line.Length-$q-5).Replace('""','"')
  $parts=[Collections.Generic.List[string]]::new()
  for($p=0;$p -lt $literal.Length;$p+=350){$parts.Add((VbaString $literal.Substring($p,[Math]::Min(350,$literal.Length-$p))))}
  $canon.Add($prefix+($parts -join " & _`r`n            "))
 }
 $mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_input_reset.bas'))+"`r`n"+($canon -join "`r`n"))
 foreach($sh in $wb.Worksheets){$sh.Activate();$xl.ActiveWindow.DisplayGridlines=$true}
 $wb.Worksheets.Item($active).Activate()
 $xl.Calculation=-4105;$wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true;$wb=$xl.Workbooks.Open($dst)
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null
 $xl.CalculateFullRebuild();$wb.ForceFullCalculation=$true;$wb.Save();$wb.Close($false);$wb=$null
 Write-Host "CANDIDATE_SHA256=$((Get-FileHash -LiteralPath $dst).Hash)"
}catch{
 Write-Host ("BUILD_FAILURE="+$_.Exception.Message);Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw
}finally{
 if($null -ne $wb){try{$wb.Close($false)}catch{}}
 if($null -ne $xl){try{$xl.AutomationSecurity=$security;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
}
