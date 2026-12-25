#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=$null;$wb=$null;$probe=$null;$tmpIns=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Near($actual,[double]$expected,[string]$label){Check (($null -ne $actual) -and ($actual -is [double] -or $actual -is [int]) -and [Math]::Abs([double]$actual-$expected) -lt 1e-7) "$label expected=$expected actual=$actual"}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($path,0,$true)
 $cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량');$m1=$wb.Worksheets.Item('1월');$m2=$wb.Worksheets.Item('2월');$m3=$wb.Worksheets.Item('3월');$m8=$wb.Worksheets.Item('8월')

 # 1. Headers, settings structure, buttons, blank E & I across all 12 months
 Check ([string]$cfg.Range('A13').Value2 -ceq '오전급량 기준시각') '설정 A13 label'
 Near $cfg.Range('B13').Value2 (8/24) '설정 B13=08:00'
 Check ([string]$cfg.Range('A14').Value2 -ceq '오후급량 기준시각') '설정 A14 label'
 Near $cfg.Range('B14').Value2 (19/24) '설정 B14=19:00'
 Check ([string]$cfg.Range('B15').Value2 -ceq '정상' -and [string]$cfg.Range('B16').Value2 -ceq '정상' -and [string]$cfg.Range('B17').Value2 -ceq '정상') '설정 B15:B17 정상'
 Check ($cfg.Range('B18').Value2 -eq 2027) '설정 B18=2027'
 Check ($null -ne $cfg.Shapes.Item('btnRegenerate') -and $null -ne $cfg.Shapes.Item('btnImportInsarang')) 'both buttons exist'
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  Check ([string]$sh.Range('E1').Value2 -ceq '추가제외') "${m}월 E1=추가제외"
  Check ([string]$sh.Range('I1').Value2 -ceq '급량조정') "${m}월 I1=급량조정"
  Check ([string]$sh.Range('J1').Value2 -ceq '비고' -and [string]$sh.Range('K1').Value2 -ceq '급량사용' -and [string]$sh.Range('L1').Value2 -ceq '사용금액') "${m}월 J/K/L headers"
  Check (-not $sh.Range('E2').HasFormula -and $null -eq $sh.Range('E2').Value2) "${m}월 E2 blank"
  Check (-not $sh.Range("E$last").HasFormula -and $null -eq $sh.Range("E$last").Value2) "${m}월 E$last blank"
  Check ($null -eq $sh.Range('I2').Value2 -and $null -eq $sh.Range("I$last").Value2) "${m}월 I blank"
 }

 # 2. V33AppearanceDamaged must be False on all canonical input ranges
 foreach($r in 1..14){Check (-not $xl.Run('V33AppearanceDamaged',$cfg,$cfg.Range("B$r"))) "설정!B$r not damaged"}
 Check (-not $xl.Run('V33AppearanceDamaged',$m1,$m1.Range('B2:E5,I2:L5'))) '1월 inputs not damaged'
 Check (-not $xl.Run('V33AppearanceDamaged',$m2,$m2.Range('B2:E5,I2:L5'))) '2월 inputs not damaged'

 # 3. Improvement #1 & #2: Shorthand time input & blank E auto-deduction
 $m1.Range('C5').Value2=600;$m1.Range('D5').Value2=2000
 Near $m1.Range('C5').Value2 (6/24) 'C5 600->06:00'
 Near $m1.Range('D5').Value2 (20/24) 'D5 2000->20:00'
 Near $m1.Range('F5').Value2 (4/24) '현업 06:00~20:00 blank E => 4:00'
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) '현업 06:00~20:00 meals=2'

 $m1.Range('E5').Value2=30
 Near $m1.Range('E5').Value2 (30/1440) 'E5 30->00:30'
 Near $m1.Range('F5').Value2 (3.5/24) '현업 06:00~20:00 E=30 => 3:30'
 $m1.Range('E5').Value2=130
 Near $m1.Range('E5').Value2 (90/1440) 'E5 130->01:30'
 Near $m1.Range('F5').Value2 (2.5/24) '현업 06:00~20:00 E=130 => 2:30'
 $m1.Range('E5').ClearContents()|Out-Null
 Check ($null -eq $m1.Range('E5').Value2) 'E5 clear allowed'
 Near $m1.Range('F5').Value2 (4/24) 'E5 cleared => 4:00'

 # Invalid shorthand rejected & rolled back
 $m1.Range('C5').Value2=8;Near $m1.Range('C5').Value2 (6/24) 'C5=8 rejected'
 $m1.Range('C5').Value2=860;Near $m1.Range('C5').Value2 (6/24) 'C5=860 rejected'
 $m1.Range('D5').Value2=2400;Near $m1.Range('D5').Value2 (20/24) 'D5=2400 rejected'
 $m1.Range('E5').Value2=60;Check ($null -eq $m1.Range('E5').Value2) 'E5=60 rejected'

 # Holiday duty B6=예 shorthand normalization
 $m1.Range('C2').Value2=1000;$m1.Range('D2').Value2=1630
 Near $m1.Range('C2').Value2 (9/24) 'holiday B6=예 1000->09:00'
 Near $m1.Range('D2').Value2 (18/24) 'holiday B6=예 1630->18:00'
 Check ($m1.Range('F36').Value2 -eq 1) 'holiday duty counted'
 $m1.Range('C2:D2').ClearContents()|Out-Null

 # 4. Improvement #3: Configurable meal cutoffs (B13/B14) + I 급량조정 + 부가규칙 amber CF
 $cfg.Range('B13').Value2=730;$cfg.Range('B14').Value2=2000
 Near $cfg.Range('B13').Value2 (7.5/24) 'B13 730->07:30'
 Near $cfg.Range('B14').Value2 (20/24) 'B14 2000->20:00'
 $cfg.Range('B13').Value2=2030;Near $cfg.Range('B13').Value2 (7.5/24) 'B13>B14 rejected'
 $m1.Range('C5').Value2=800;$m1.Range('D5').Value2=1930
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 0) '08:00~19:30 with 07:30/20:00 cutoffs => 0 meals'
 $cfg.Range('B13').Value2=800;$cfg.Range('B14').Value2=1900
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) '08:00~19:30 with 08:00/19:00 cutoffs => 2 meals'

 # I 급량조정 dropdown overrides & rollback
 $m1.Range('I5').Value2='오후제외'
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 0) 'I=오후제외 => G=1, H=0'
 $m1.Range('I5').Value2='오전제외'
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 1) 'I=오전제외 => G=0, H=1'
 $m1.Range('I5').Value2='모두제외'
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 0) 'I=모두제외 => G=0, H=0'
 $m1.Range('I5').Value2='잘못된값'
 Check ([string]$m1.Range('I5').Value2 -ceq '모두제외') 'invalid I rejected & restored'
 $m1.Range('I5').ClearContents()|Out-Null
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) 'I cleared => G=1, H=1'

 # 부가규칙: E>0 pushes C+E > B13 and D-E < B14 => soft amber DisplayFormat on G, H, I
 $m1.Range('C5').Value2=745;$m1.Range('D5').Value2=1915;$m1.Range('E5').Value2=30
 $amber=0xCCF2FF
 Check ($m1.Range('G5').DisplayFormat.Interior.Color -eq $amber) '부가규칙 G5 amber hint ON'
 Check ($m1.Range('H5').DisplayFormat.Interior.Color -eq $amber) '부가규칙 H5 amber hint ON'
 Check ($m1.Range('I5').DisplayFormat.Interior.Color -eq $amber) '부가규칙 I5 amber hint ON'
 $m1.Range('I5').Value2='오후제외'
 Check ($m1.Range('H5').DisplayFormat.Interior.Color -ne $amber) '부가규칙 H5 amber cleared after 오후제외'
 Check ($m1.Range('G5').DisplayFormat.Interior.Color -eq $amber) '부가규칙 G5 amber still ON'
 $m1.Range('I5').Value2='모두제외'
 Check ($m1.Range('G5').DisplayFormat.Interior.Color -ne $amber -and $m1.Range('I5').DisplayFormat.Interior.Color -ne $amber) '부가규칙 all amber cleared after 모두제외'
 $m1.Range('C5:E5,I5').ClearContents()|Out-Null

 # Shifted K/L ledger link still works
 $vendor=[string]$led.Range('A2').Value2
 $m1.Range('K5').Value2=$vendor;$m1.Range('L5').Value2=9000
 Near $led.Range('O2').Value2 9000 'shifted K/L -> 급량!O2=9000'
 $m1.Range('K5:L5').ClearContents()|Out-Null

 # Non-field preset paste G2:G15 -> B1 + immediate 3월 M1:N9 formatting
 $cfg.Activate()
 $cfg.Range('G2:G15').Copy()|Out-Null
 $cfg.Range('B1').PasteSpecial(-4104)|Out-Null
 $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null
 $m3.Activate()
 Check ($m3.Range('N1').Text -eq '177') "3월 N1 formatted (actual=$($m3.Range('N1').Text))"
 Check ($m3.Range('N5').Text -eq '30:00') "3월 N5 formatted (actual=$($m3.Range('N5').Text))"
 Check ($m3.Range('N9').Text -eq '10:00') "3월 N9 formatted (actual=$($m3.Range('N9').Text))"
 # Non-field 08:00~19:30 with dinner 18:00~19:00 => E blank, I=오후제외 => F=1:30, G=1, H=0, F33=11:30
 $m1.Range('C5').Value2=800;$m1.Range('D5').Value2=1930;$m1.Range('I5').Value2='오후제외'
 Near $m1.Range('F5').Value2 (1.5/24) '비현업 800~1930 => 1:30'
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 0) '비현업 800~1930 I=오후제외 => G=1, H=0'
 Near $m1.Range('F33').Value2 (11.5/24) '비현업 monthly raw=11:30'
 # Holiday B6=아니오 with I=오전제외
 $m1.Range('C2').Value2=900;$m1.Range('D2').Value2=1200
 Check ($m1.Range('G2').Value2 -eq 1) '휴일 900~1200 meal=1'
 $m1.Range('I2').Value2='오전제외'
 Check ($m1.Range('G2').Value2 -eq 0) '휴일 900~1200 I=오전제외 => meal=0'
 $m1.Range('C2:E2,I2,C5:E5,I5').ClearContents()|Out-Null

 # Restore 현업 preset F2:F15 -> B1 for Improvement #4 test
 $cfg.Activate()
 $cfg.Range('F2:F15').Copy()|Out-Null
 $cfg.Range('B1').PasteSpecial(-4104)|Out-Null
 $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null

 # 5. Improvement #4: Insarang importer on synthetic anonymized 30-col workbook
 $tmpIns=Join-Path ([IO.Path]::GetTempPath()) ("insarang_synth_" + [Guid]::NewGuid().ToString('N') + ".xlsx")
 $fw=$xl.Workbooks.Add();$fs=$fw.Worksheets.Item(1)
 $hdrs=@('0','No.','근무일자','부서','직급','고유식별번호','성명','생년월일','근무형태','현업여부','휴일구분','자료구분','결재상태','출근(기본)','퇴근(기본)','출근(신청)','퇴근(신청)','출근(실제)','퇴근(실제)','총초과(분)','제외(분)','수당시간(분)','c23','c24','c25','c26','c27','c28','c29','근무내역')
 for($c=1;$c -le 30;$c++){$fs.Cells.Item(1,$c).Value2=$hdrs[$c-1]}
 $synth=@(
  # Row 2..4: 2027-08-01 (Sun, holiday duty) 사전/확인/정산
  @('','1','2027-08-01','부서A','직급A','EMP001','테스터A','01/01','정규','현업','휴일','사전','결재완료','09:00','18:00','09:00','19:00','00:00','00:00','600','0','0','','','','','','','','[휴일근무]업무'),
  @('','2','2027-08-01','부서A','직급A','EMP001','테스터A','01/01','정규','현업','휴일','확인','결재완료','09:00','18:00','09:00','19:00','08:55','18:04','544','0','0','','','','','','','','[휴일근무]업무'),
  @('','3','2027-08-01','부서A','직급A','EMP001','테스터A','01/01','정규','현업','휴일','정산','처리','09:00','18:00','09:00','19:00','08:57','18:04','544','0','0','','','','','','','','[휴일근무]업무'),
  # Row 5: 2027-08-18 (Wed, weekday) req=09:00~22:00, act=04:54~20:06 => MUST clamp to 09:00~20:06!
  @('','4','2027-08-18','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','정산','처리','09:00','18:00','09:00','22:00','04:54','20:06','126','0','126','','','','','','','','점검업무'),
  # Row 6: 2027-08-19 (Thu, weekday) extra excl 30m, act=06:00~20:00 => F=3:30, E=00:30
  @('','5','2027-08-19','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','정산','처리','09:00','18:00','04:00','22:00','06:00','20:00','300','30','270','','','','','','','','점검업무'),
  # Row 7: 2027-08-20 (Fri, weekday) rejected -> MUST skip
  @('','6','2027-08-20','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','확인','반려','09:00','18:00','04:00','22:00','06:00','20:00','300','0','0','','','','','','','','점검업무'),
  # Row 8: 2027-08-23 (Mon) other employee EMP002 -> MUST filter out when EMP001 selected
  @('','7','2027-08-23','부서A','직급A','EMP002','테스터B','02/02','정규','현업','평일','정산','처리','09:00','18:00','04:00','22:00','06:00','20:00','300','0','300','','','','','','','','다른직원')
 )
 for($i=0;$i -lt $synth.Count;$i++){
  for($c=1;$c -le 30;$c++){$fs.Cells.Item($i+2,$c).NumberFormat='@';$fs.Cells.Item($i+2,$c).Value2=$synth[$i][$c-1]}
 }
 $fw.SaveAs($tmpIns,51);$fw.Close($false)

 # Put pre-existing E(추가제외), I(급량조정), J(비고) on 8/18 (where Insarang has 제외=0) to verify ALL THREE are preserved on overwrite!
 $m8.Range('E19').Value2=15;$m8.Range('I19').Value2='오후제외';$m8.Range('J19').Value2='기존메모유지'
 $sum=[string]$xl.Run("'$($wb.Name)'!V34ImportInsarangCore",$tmpIns,'EMP001|테스터A','overwrite',$true,$true,$false)
 Check ($sum.Contains('평일 반영: 2건') -and $sum.Contains('휴일 반영: 1건')) "insarang summary counts ($sum)"
 Check ($sum.Contains('신청시간 범위 보정(클램핑): 1건 (8/18)')) "insarang summary clamped ($sum)"
 Check ($m8.Range('F36').Value2 -eq 1) 'insarang 8/1 holiday duty=1'
 Near $m8.Range('C19').Value2 (9/24) 'insarang 8/18 C clamped to 09:00'
 Near $m8.Range('D19').Value2 (1206/1440) 'insarang 8/18 D=20:06'
 Near $m8.Range('E19').Value2 (15/1440) 'insarang preserved existing E19=00:15'
 Check ([string]$m8.Range('I19').Value2 -ceq '오후제외') 'insarang preserved existing I19=오후제외'
 Near $m8.Range('F19').Value2 (45/1440) 'insarang 8/18 F=0:45 with preserved E19=00:15'
 Check ($m8.Range('G19').Value2 -eq 0 -and $m8.Range('H19').Value2 -eq 0) 'insarang 8/18 G=0, H=0 with preserved I19=오후제외'
 Check ([string]$m8.Range('J19').Value2 -ceq '기존메모유지') 'insarang preserved J19 비고'
 Check ($null -eq $m8.Range('J2').Value2 -and $null -eq $m8.Range('J20').Value2) 'insarang left J2/J20 blank'
 Near $m8.Range('E20').Value2 (30/1440) 'insarang filled blank E20=00:30 from 제외(분)=30'
 Near $m8.Range('F20').Value2 (3.5/24) 'insarang 8/19 F=3:30'
 # Re-import with existing E20=00:45 (different from Insarang 제외=30) -> must keep 00:45 and note in summary!
 $m8.Range('E20').Value2=45
 $sumKeep=[string]$xl.Run("'$($wb.Name)'!V34ImportInsarangCore",$tmpIns,'EMP001|테스터A','overwrite',$true,$true,$false)
 Near $m8.Range('E20').Value2 (45/1440) 'insarang kept existing E20=00:45 even when Insarang excl=30'
 Check ($sumKeep.Contains('기존 추가제외(E열) 유지 1건 (8/19')) "insarang noted kept E20 ($sumKeep)"
 Check ($null -eq $m8.Range('C21').Value2) 'insarang skipped rejected 8/20'
 Check ($null -eq $m8.Range('C24').Value2) 'insarang filtered out EMP002 8/23'

 # Verify fill mode skips existing days
 $m8.Range('C19').Value2=830
 $sumFill=[string]$xl.Run("'$($wb.Name)'!V34ImportInsarangCore",$tmpIns,'EMP001|테스터A','fill',$true,$true,$false)
 Near $m8.Range('C19').Value2 (8.5/24) 'insarang fill mode kept existing 8/18'
 Check ($sumFill.Contains('기존기록 유지 3건')) "insarang fill skipped 3 existing ($sumFill)"

 # 6. Regeneration to 2028 preserves blank E & I, v3.4 formulas, B13:B14, leap 2/29, and ALL 12 months layout intact
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  Check ($xl.Run('V33DatesCanonical',$sh,$m)) "2028 ${m}월 V33DatesCanonical"
  Check ($xl.Run('V33LayoutIntact',$sh,$m)) "2028 ${m}월 V33LayoutIntact"
 }
 Check ($null -eq $m2.Range('E30').Value2 -and $null -eq $m2.Range('I30').Value2) '2028 2/29 E30 & I30 blank'
 Near $cfg.Range('B13').Value2 (8/24) '2028 reset preserved B13'
 Near $cfg.Range('B14').Value2 (19/24) '2028 reset preserved B14'
 $m2.Range('C30').Value2=600;$m2.Range('D30').Value2=2000;$m2.Range('I30').Value2='오후제외'
 Near $m2.Range('F30').Value2 (4/24) '2028 2/29 F30=4:00'
 Check ($m2.Range('G30').Value2 -eq 1 -and $m2.Range('H30').Value2 -eq 0) '2028 2/29 I30=오후제외'

 # 7. Zero text clipping across all non-empty cells in 설정!A1:K57
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 $seen=New-Object 'System.Collections.Generic.HashSet[string]'
 for($row=1;$row -le 57;$row++){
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
}finally{
 if($probe){try{$probe.Close($false)}catch{}}
 if($wb){try{$wb.Close($false)}catch{}}
 if($xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
 if($tmpIns -and (Test-Path -LiteralPath $tmpIns)){Remove-Item -LiteralPath $tmpIns -Force -ErrorAction SilentlyContinue}
}
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'candidate changed'}
