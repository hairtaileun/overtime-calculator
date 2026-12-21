#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src).Hash -ine 'b480185e63e43249ad3b717de0dabd9b1396ea82cdf43a77e7fa04a8200b27b3'){throw 'Unexpected source digest'}
$dst=[IO.Path]::GetFullPath($Output)
if(Test-Path -LiteralPath $dst){throw 'Output exists'}
Copy-Item -LiteralPath $src -Destination $dst
function LastRow([int]$m){if($m -eq 2){return 30};if($m -in 4,6,9,11){return 31};return 32}
function Set-Guard($sh,[string]$addr,[int]$config){
 $cell=$sh.Range($addr);$f=[string]$cell.Formula
 if(-not $f.StartsWith('=')){throw "Not formula $($sh.Name) $addr"}
 $cell.Formula=('=IF(OR(설정!$B$12<>"정상",설정!$B$'+$config+'<>"정상"),"설정 오류",'+$f.Substring(1)+')')
}
function Write-Module($mod,[string]$p,[string]$new){
 $s=$mod.ProcStartLine($p,0);$n=$mod.ProcCountLines($p,0)
 $mod.DeleteLines($s,$n);$mod.InsertLines($s,$new)
}
$xl=$null;$wb=$null;$security=$null
try{
 $xl=New-Object -ComObject Excel.Application
 $xl.Visible=$false;$xl.DisplayAlerts=$false
 $security=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst)
 $xl.EnableEvents=$false
 $cfg=$wb.Worksheets.Item('설정')
 $cfg.Range('A12').Value2='인정시간 설정 확인'
 $cfg.Range('A13').Value2='급량 설정 확인'
 $cfg.Range('A14').Value2='초근 설정 확인'
 $cfg.Range('A15').Value2='생성된 기준년도'
 $cfg.Range('B15').Value2=2026
 $cfg.Range('B4').Value2=6/24;$cfg.Range('B5').Value2=23/24
 $cfg.Range('B12').Formula='=IFERROR(IF(AND(COUNT(B1,B2,B4,B5,B15)=5,B1=B15,B1=INT(B1),B1>=1901,B1<=9998,B2>=0,B2<=24,B4>=0,B4<B5,B5<1,OR(B6="예",B6="아니오")),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('B13').Formula='=IFERROR(IF(AND(COUNT(B7)=1,B7>=0,B7=INT(B7),OR(B10="아니오",AND(B10="예",COUNT(B9)=1,B9>=0,B9=INT(B9)))),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('B14').Formula='=IFERROR(IF(AND(COUNT(B3)=1,B3>=0,OR(B11="아니오",AND(B11="예",COUNT(B8)=1,B8>=0))),"정상","설정 오류"),"설정 오류")'
 $cfg.Range('B15').NumberFormat='0'
 $cfg.Range('E1').Value2='설정 B1:B11을 수정합니다. B12:B15는 상태 확인용입니다. 오른쪽 예시는 참고용입니다.'
 $cfg.Range('E6').Value2='B1 변경 또는 재생성 버튼 사용 시 초기화 경고가 표시됩니다. 아니오를 선택하면 기존 기록을 유지합니다.'
 $cfg.Range('E7').Value2='2027년은 주말과 공식 공휴일을 자동 지정합니다. 다른 해의 공휴일·추가 지정 휴일은 B열에서 직접 변경합니다.'
 $cfg.Range('E23').Value2='평일 B2=4일 때만 출근 08:00 이상 09:00 미만→09:00, 퇴근 18:00 초과 19:01 미만→18:00 보정합니다.'
 $cfg.Range('E31').Value2='N/O열 입력 오류를 확인하세요. 잘못된 행은 계산하지 않으며 설정 오류는 인정합계를 표시하지 않습니다.'
 $cfg.Range('A:A').ColumnWidth=24
 $ledger=$wb.Worksheets.Item('급량')
 $ledger.Range('A1').Value2='사용처'
 $table=$ledger.ListObjects.Add(1,$ledger.Range('A1:Q30'),[Type]::Missing,1)
 $table.Name='V33Ledger';$table.TableStyle=''
 $wb.Names.Add('V33Vendors','=V33Ledger[사용처]')|Out-Null
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월');$last=LastRow $m;$sum=$last+1
  $sh.Range('N1').Value2='근무 입력 확인';$sh.Range('O1').Value2='급량비 입력 확인'
  $sh.Range('N:O').ColumnWidth=21
  for($r=2;$r -le $last;$r++){
   $a='A'+$r;$b='B'+$r;$c='C'+$r;$d='D'+$r;$e='E'+$r;$j='J'+$r;$k='K'+$r;$n='N'+$r
   # A references generated year, not a proposed year if macros are disabled.
   $sh.Range($a).Formula=([string]$sh.Range($a).Formula).Replace('설정!$B$1','설정!$B$15')
   $sh.Range($n).Formula=('=IFERROR(IF({0}="",IF(OR({1}<>"",{2}<>"",{3}<>""),"없는 날짜",""),IF(OR(AND({1}<>"평일",{1}<>"휴일"),AND({2}<>"",OR(COUNT({2})<>1,{2}<0,{2}>=1)),AND({3}<>"",OR(COUNT({3})<>1,{3}<0,{3}>=1)),AND({2}<>"",{3}<>"",{3}<{2}),COUNT({4})<>1,{4}<0,{4}>=1),"입력 오류","")),"입력 오류")' -f $a,$b,$c,$d,$e)
   $f=('=IF(OR({0}<>"",{1}="",{2}="",설정!$B$12<>"정상"),0,IF({3}="휴일",IF(설정!$B$6="예",MIN(설정!$B$2/24,MAX(0,MIN({2},설정!$B$5)-MAX({1},설정!$B$4)-{4})),0),MIN(설정!$B$2/24,MAX(0,MIN(IF(AND(설정!$B$2=4,{2}>TIME(18,0,0),{2}<TIME(19,1,0)),TIME(18,0,0),{2}),설정!$B$5)-MAX(IF(AND(설정!$B$2=4,{1}>=TIME(8,0,0),{1}<TIME(9,0,0)),TIME(9,0,0),{1}),설정!$B$4)-TIME(9,0,0)-{4}))))' -f $n,$c,$d,$b,$e)
   $sh.Range('F'+$r).Formula=$f
   $sh.Range('G'+$r).Formula=('=IF(OR({0}<>"",{1}="",설정!$B$12<>"정상"),0,IF({2}="휴일",IF(AND(설정!$B$6="예",ROUND($F{3}*86400,0)>=3660),1,0),IF(AND({4}<>"",{4}<=TIME(7,59,59)),1,0)))' -f $n,$a,$b,$r,$c)
   $sh.Range('H'+$r).Formula=('=IF(OR({0}<>"",{1}="",설정!$B$12<>"정상"),0,IF({2}="평일",IF(AND({3}<>"",{3}>=TIME(19,1,0)),1,0),0))' -f $n,$a,$b,$d)
   $sh.Range('O'+$r).Formula=('=IFERROR(IF(AND({0}="",{1}=""),"",IF(OR({2}="",{0}="",COUNT({1})<>1,{1}<0,SUMPRODUCT(--(V33Vendors={0}))<>1),"사용처/금액 오류","")),"사용처/금액 오류")' -f $j,$k,$a)
  }
  $sh.Range('N'+$sum).Formula=('=IF(COUNTIF(N2:N{0},"?*")=0,"","입력 오류 "&COUNTIF(N2:N{0},"?*")&"건")' -f $last)
  $sh.Range('O'+$sum).Formula=('=IF(COUNTIF(O2:O{0},"?*")=0,"","장부 오류 "&COUNTIF(O2:O{0},"?*")&"건")' -f $last)
  foreach($r in $sum,($sum+1),($sum+2)){Set-Guard $sh ('H'+$r) 13}
  foreach($r in ($sum+1),($sum+2)){Set-Guard $sh ('F'+$r) 14}
  $sh.Range('F'+($sum+3)).Formula=('=IF(OR(설정!$B$12<>"정상",설정!$B$6<>"아니오"),0,COUNTIFS(A2:A{0},"?*",B2:B{0},"휴일",C2:C{0},"<>",N2:N{0},""))' -f $last)
  if($m%3 -eq 0){
   foreach($r in ((1..8)+(17..18))){Set-Guard $sh ('M'+$r) 14}
   foreach($r in 9..16){Set-Guard $sh ('M'+$r) 13}
  }else{foreach($r in 1,2){Set-Guard $sh ('M'+$r) 14}}
  $sh.Range('J:J').Validation.Delete()
  $dv=$sh.Range('J2:J'+$last).Validation
  $dv.Add(3,1,1,'=V33Vendors');$dv.IgnoreBlank=$true;$dv.ShowError=$true
 }
 # Use single-quoted format string to keep Excel dollar signs literal.
 $items=foreach($m in 1..12){$last=LastRow $m; ('SUMIFS(''{0}월''!$K$2:$K${1},''{0}월''!$J$2:$J${1},"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A2,"~","~~"),"*","~*"),"?","~?"),''{0}월''!$O$2:$O${1},"")' -f $m,$last)}
 $ledger.Range('O2').Formula=('=IF(A2="","",IF(SUMPRODUCT(--(V33Vendors=A2))<>1,"중복",SUM('+($items -join ',')+')))')
 $ledger.Range('P2').Formula='=IF(A2="","",IF(COUNT(O2)<>1,"중복",IF(OR(COUNTA(B2:N2)<>COUNT(B2:N2),MIN(B2:N2)<0),"금액 오류",SUM(B2:N2)-O2)))'
 $ledger.Range('O2:O30').FormulaR1C1=$ledger.Range('O2').FormulaR1C1
 $ledger.Range('P2:P30').FormulaR1C1=$ledger.Range('P2').FormulaR1C1
 $mod=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $mod.InsertLines($mod.CountOfDeclarationLines+1,'Private v33Vendors As Object')
 Write-Module $mod 'Workbook_SheetChange' (Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_workbook_events.bas'))
 $openStart=$mod.ProcStartLine('Workbook_Open',0);$openCount=$mod.ProcCountLines('Workbook_Open',0)
 Write-Host $mod.Lines($openStart,$openCount)
 $mod.InsertLines($mod.ProcBodyLine('Workbook_Open',0)+1,'    V33CaptureVendors')
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 Write-Module $mod 'RegenerateAllMonthB' (Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_reset_module.bas'))
 $wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true
 $wb=$xl.Workbooks.Open($dst)
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null
 $xl.Calculation=-4105;$xl.CalculateFullRebuild()
 $wb.ForceFullCalculation=$true
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "CANDIDATE_SHA256=$((Get-FileHash -LiteralPath $dst).Hash)"
}finally{
 if($null -ne $wb){try{$wb.Close($false)}catch{}}
 if($null -ne $xl){try{$xl.AutomationSecurity=$security;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
}
