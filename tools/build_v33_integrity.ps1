#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ine '66c820b647e54fae4001f60bd9518c4d8c55b6cbaed79e4d284c84fcab0e0d6c'){throw 'Unexpected source digest'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'}
Copy-Item -LiteralPath $src -Destination $dst
function LastRow([int]$m){if($m -eq 2){return 30};if($m -in 4,6,9,11){return 31};return 32}
function DelProc($mod,[string]$p){$s=$mod.ProcStartLine($p,0);$n=$mod.ProcCountLines($p,0);$mod.DeleteLines($s,$n)}
function RGB([int]$r,[int]$g,[int]$b){return $r+256*$g+65536*$b}
function VbaString([string]$s){return '"'+$s.Replace('"','""')+'"'}
function Grid($range){$range.Borders.LineStyle=-4142;foreach($edge in 7,8,9,10,12){$b=$range.Borders.Item($edge);$b.LineStyle=1;$b.Weight=2;$b.Color=(RGB 215 220 227)}}
function Header($range){$range.Interior.Color=(RGB 65 82 99);$range.Font.Color=(RGB 255 255 255);$range.Font.Bold=$true;$range.HorizontalAlignment=-4108;$range.VerticalAlignment=-4108}
function ErrorCF($range,[string]$formula){$fc=$range.FormatConditions.Add(2,[Type]::Missing,$formula);$fc.Interior.Color=(RGB 252 228 225);$fc.Font.Color=(RGB 153 32 32);$fc.SetFirstPriority();$fc.StopIfTrue=$true}
function InputDV($range,[double]$max,[string]$title,[string]$message){$dv=$range.Validation;$dv.Delete();$dv.Add(2,1,1,0,$max);$dv.IgnoreBlank=$true;$dv.InputTitle=$title;$dv.InputMessage=$message;$dv.ErrorTitle='잘못된 값';$dv.ErrorMessage=$message;$dv.ShowInput=$true;$dv.ShowError=$true}
$xl=$null;$wb=$null;$security=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$security=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false;$xl.Calculation=-4135
 $cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량')
 $wb.Names.Add('V33GeneratedYear','=2027')|Out-Null
 $cfg.Range('B15').Formula='=V33GeneratedYear'
 $cfg.Range('B12').Formula='=IFERROR(IF(AND(COUNT(B1,B2,B4,B5,B15)=5,B1=V33GeneratedYear,B15=V33GeneratedYear,B1=INT(B1),B1>=1901,B1<=9998,B2>=0,B2<=24,B4>=0,B4<B5,B5<1,OR(B6="예",B6="아니오")),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('B13').Formula='=IFERROR(IF(AND(COUNT(B7)=1,B7>=0,B7=INT(B7),IF(B10="아니오",TRUE,IF(B10="예",AND(COUNT(B9)=1,B9>=0,B9=INT(B9)),FALSE))),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('B14').Formula='=IFERROR(IF(AND(COUNT(B3)=1,B3>=0,IF(B11="아니오",TRUE,IF(B11="예",AND(COUNT(B8)=1,B8>=0),FALSE))),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('E31').Value2='근무 오류(N열)와 급량 오류(O열)는 자동 확인용입니다. 붉게 표시된 입력을 수정하세요. 오류 행은 집계에서 제외합니다.'
 $cfg.Range('E8').Value2='B2·B3·B8은 시간 수치(예: 67), B4·B5는 hh:mm, B6은 휴일초근 여부입니다.'
 $cfg.Range('E30').Value2='급량 사용처·신청금액을 입력하고 각 월 J/K에 사용 내역을 기록합니다. 정렬은 날짜를 포함한 A:K 전체, 급량은 표 전체를 정렬합니다.'
 $cfg.Range('B2:B3').NumberFormat='0.00';$cfg.Range('B8').NumberFormat='0.00'
 InputDV $cfg.Range('B2') 24 '시간 수치' '8처럼 시간 수치를 입력하세요. 08:00 형식이 아닙니다.'
 InputDV $cfg.Range('B3') 744 '시간 수치' '67처럼 시간 수치를 입력하세요. 67:00 형식이 아닙니다.'
 InputDV $cfg.Range('B8') 2208 '시간 수치' '177처럼 시간 수치를 입력하세요. 177:00 형식이 아닙니다.'
 $cfg.Range('A2').Value2='일일상한(시간)';$cfg.Range('A3').Value2='월상한(시간)';$cfg.Range('A8').Value2='분기초근상한(시간)'
 $cfg.Range('A1:B15').Font.Color=(RGB 33 47 61);$cfg.Range('A1:B15').Font.Bold=$false
 $cfg.Range('A1:A11').Interior.Color=(RGB 237 241 246);$cfg.Range('A1:A11').Font.Bold=$true
 $cfg.Range('B1:B11').Interior.Color=(RGB 255 250 231);$cfg.Range('B1:B11').Font.Bold=$true
 $cfg.Range('A12:B15').Interior.Color=(RGB 244 246 248);Grid $cfg.Range('A1:B15')
 ErrorCF $cfg.Range('B12:B14') '=B12="설정 오류"'
 $cfg.Range('E11:F11').Interior.Color=(RGB 237 241 246);$cfg.Range('H11:I11').Interior.Color=(RGB 237 241 246)
 foreach($a in 'F12:F16','I12:I16'){$cfg.Range($a).Interior.Color=(RGB 237 241 246);$cfg.Range($a).Font.Color=(RGB 33 47 61)}
 # Native table remains, but vendor IDs are literal text (001 and 1 are different).
 $led.Range('A:A').NumberFormat='@'
 $wb.Names.Add('V33VendorOptions','=INDEX(V33Vendors,1):INDEX(V33Vendors,IFERROR(LOOKUP(2,1/(V33Vendors<>""),ROW(V33Vendors))-ROW(INDEX(V33Vendors,1))+1,1))')|Out-Null
 $tbl=$led.ListObjects.Item('V33Ledger');$tbl.TableStyle='';$tbl.ShowTableStyleRowStripes=$false
 $led.Range('A1:Q30').Font.Color=(RGB 33 47 61);$led.Range('A2:Q30').Interior.Color=(RGB 255 255 255);Grid $led.Range('A1:Q30');Header $led.Range('A1:Q1')
 $led.Range('O2:P30').Interior.Color=(RGB 235 243 249);$led.Range('O2:P30').Font.Bold=$true
 $led.Range('O:P').ColumnWidth=18
 ErrorCF $led.Range('A2:Q30') '=OR(AND(ISTEXT($O2),$O2<>""),AND(ISTEXT($P2),$P2<>""))'
 # Previous calculation formulas are kept in canonical templates for regeneration.
 $lines=[Collections.Generic.List[string]]::new();$lines.Add('Public Sub V33RestoreMonth(ByVal sh As Worksheet, ByVal m As Long, ByVal lastRow As Long)')
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월');$last=LastRow $m;$sum=$last+1
  if($m -eq 4){$sh.Range('I2:I28').UnMerge()}
  $sh.Range('A1').Value2='날짜';$sh.Range('N1').Value2='근무 오류';$sh.Range('O1').Value2='급량 오류'
  $sh.Range('N:O').ColumnWidth=16;$sh.Range('A2:A'+$last).NumberFormat='mm"월 "dd"일"'
  $sh.Range('J:J').NumberFormat='@';$sh.Range('J:J').Validation.Delete();$dv=$sh.Range('J2:J'+$last).Validation;$dv.Add(3,1,1,'=V33VendorOptions');$dv.IgnoreBlank=$true;$dv.ShowError=$true
  $sh.Range('A2:A'+$last).FormatConditions.Delete()
  $sh.Range('A1:O'+$last).Font.Color=(RGB 33 47 61)
  $sh.Range('A2:K'+$last).Interior.Color=(RGB 255 255 255);Grid $sh.Range('A1:K'+$last);Header $sh.Range('A1:K1')
  $sh.Range('F2:H'+$last).Interior.Color=(RGB 239 244 248)
  $sh.Range('N2:O'+$last).Interior.Color=(RGB 255 255 255);$sh.Range('N2:O'+$last).Borders.LineStyle=-4142;Header $sh.Range('N1:O1')
  $holiday=$sh.Range('A2:B'+$last).FormatConditions.Add(2,[Type]::Missing,'=$B2="휴일"');$holiday.Interior.Color=(RGB 249 235 235);$holiday.Font.Color=(RGB 146 50 50)
  ErrorCF $sh.Range('B2:E'+$last) '=$N2<>""';ErrorCF $sh.Range('I2:I'+$last) '=AND($A2="",$I2<>"")';ErrorCF $sh.Range('J2:K'+$last) '=$O2<>""'
  ErrorCF $sh.Range('N2:O'+$sum) '=N2<>""'
  $sh.Range('L1:M'+$(if($m%3 -eq 0){18}else{2})).Interior.Color=(RGB 237 241 246);$sh.Range('L1:M'+$(if($m%3 -eq 0){18}else{2})).Font.Color=(RGB 33 47 61)
  Grid $sh.Range('L1:M'+$(if($m%3 -eq 0){18}else{2}))
  foreach($a in $(if($m%3 -eq 0){@('L5:M5','L13:M13','L18:M18')}else{@('L2:M2')})){$sh.Range($a).Interior.Color=(RGB 216 233 245);$sh.Range($a).Font.Bold=$true}
  $sh.Range('D'+$sum+':H'+($sum+3)).Interior.Color=(RGB 239 244 248);$sh.Range('D'+$sum+':H'+($sum+3)).Font.Color=(RGB 33 47 61);Grid $sh.Range('D'+$sum+':H'+($sum+3))
  $sh.Range('D'+$sum).Value2='발생 초근';$sh.Range('G'+$sum).Value2='인정 급량';$sh.Range('G'+($sum+3)).Value2='발생 급량'
  if($m -eq 1 -and $sh.AutoFilterMode){$sh.AutoFilterMode=$false}
  # Validation prompts are not a substitute for paste/error handling in formulas.
  InputDV $sh.Range('C2:E'+$last) (86399/86400) '시간 입력' '00:00~23:59:59 형식으로 입력하세요.'
  for($r=2;$r -le $last;$r++){
   $a='A'+$r;$b='B'+$r;$c='C'+$r;$d='D'+$r;$e='E'+$r;$i='I'+$r;$j='J'+$r;$k='K'+$r
   $sh.Range('N'+$r).Formula=('=IFERROR(IF({0}="",IF(OR({1}<>"",{2}<>"",{3}<>"",NOT(ISFORMULA({4})),{4}<>0,{5}<>""),"없는 날짜",""),IF(OR(COUNT({0})<>1,YEAR({0})<>V33GeneratedYear,MONTH({0})<>{6},AND({1}<>"평일",{1}<>"휴일"),AND({2}<>"",OR(COUNT({2})<>1,{2}<0,{2}>=1)),AND({3}<>"",OR(COUNT({3})<>1,{3}<0,{3}>=1)),AND({2}<>"",{3}<>"",{3}<={2}),COUNT({4})<>1,{4}<0,{4}>=1),"입력 오류","")),"입력 오류")' -f $a,$b,$c,$d,$e,$i,$m)
   $sh.Range('O'+$r).Formula2=('=IFERROR(IF(AND({0}="",{1}=""),"",IF(OR({2}="",COUNT({2})<>1,YEAR({2})<>V33GeneratedYear,MONTH({2})<>{3},{0}="",LEN(TRIM(SUBSTITUTE({0},CHAR(160)," ")))=0,LEN({0})>255,COUNT({1})<>1,{1}<0,SUMPRODUCT(--IFERROR((V33Vendors&"")=({0}&""),FALSE))<>1),"사용처/금액 오류","")),"사용처/금액 오류")' -f $j,$k,$a,$m)
   foreach($col in 'F','G','H'){$x=$sh.Range($col+$r);$x.Formula='=IFERROR('+$x.Formula.Substring(1)+',0)'}
  }
  $sh.Range('F'+($sum+3)).Formula=('=IF(OR(설정!$B$12<>"정상",설정!$B$6<>"아니오"),0,COUNTIFS(A2:A{0},">0",B2:B{0},"휴일",C2:C{0},"<>",N2:N{0},""))' -f $last)
  $lines.Add('    If m = '+$m+' Then')
  foreach($col in 'E','F','G','H','N','O'){$f=[string]$sh.Range($col+'2').Formula2R1C1;$lines.Add('        sh.Range("'+$col+'2:'+$col+'" & lastRow).Formula2R1C1 = '+(VbaString $f))}
  foreach($col in 'F','H','N','O'){for($r=$sum;$r -le $sum+3;$r++){($x=$sh.Range($col+$r))|Out-Null;if($x.HasFormula){$lines.Add('        sh.Range("'+$col+$r+'").Formula = '+(VbaString ([string]$x.Formula)))}}}
  for($r=1;$r -le $(if($m%3 -eq 0){18}else{2});$r++){$x=$sh.Range('M'+$r);if($x.HasFormula){$lines.Add('        sh.Range("M'+$r+'").Formula = '+(VbaString ([string]$x.Formula)))}}
  $lines.Add('    End If')
 }
 $lines.Add('End Sub')
 # Replace just the three existing event procedures. New state declarations go above all procedures.
 $mod=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 foreach($p in 'V33UpdateVendors','V33CaptureVendors','Workbook_SheetChange'){DelProc $mod $p}
 foreach($p in 'V33CaptureDayTypes','V33Update'){$st=$mod.ProcStartLine($p,0);$ct=$mod.ProcCountLines($p,0);$old=$mod.Lines($st,$ct);$new=$old.Replace('CStr(sh.Cells(r, 2).Value2)','V33Text(sh.Cells(r, 2).Value2)');$mod.DeleteLines($st,$ct);$mod.InsertLines($st,$new)}
 $code=Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_integrity.bas')
 $split=$code.IndexOf('Private Function V33Text');$mod.InsertLines($mod.CountOfDeclarationLines+1,$code.Substring(0,$split));$mod.AddFromString($code.Substring($split))
 $mod.InsertLines($mod.ProcBodyLine('Workbook_Open',0)+1,'    V33CaptureMonths')
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 foreach($p in 'V33ApplyReset','V33RequestReset','RegenerateAllMonthB'){DelProc $mod $p}
 $mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_reset_safety.bas'))+"`r`n"+($lines -join "`r`n"))
 # Keep the workbook native, preserving VBA, controls, existing sheet views, and page setup.
 $xl.Calculation=-4105;$wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true;$wb=$xl.Workbooks.Open($dst)
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null
 $xl.CalculateFullRebuild();$wb.ForceFullCalculation=$true;$wb.Save();$wb.Close($false);$wb=$null
 Write-Host "CANDIDATE_SHA256=$((Get-FileHash -LiteralPath $dst).Hash)"
}finally{
 if($null -ne $wb){try{$wb.Close($false)}catch{}}
 if($null -ne $xl){try{$xl.AutomationSecurity=$security;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
}
