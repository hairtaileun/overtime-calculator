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
 Check ([string]$cfg.Range('A13').Value2 -ceq '오전초과 기준시각') '설정 A13 label'
 Near $cfg.Range('B13').Value2 (8/24) '설정 B13=08:00'
 Check ([string]$cfg.Range('A14').Value2 -ceq '오후초과 기준시각') '설정 A14 label'
 Near $cfg.Range('B14').Value2 (19/24) '설정 B14=19:00'
 Check ([string]$cfg.Range('A15').Value2 -ceq '보수적 기준시각') '설정 A15 label'
 Check ($cfg.Range('B15').Value2 -eq $true -and $cfg.Range('B15').NumberFormat -ceq ';;;') '설정 B15=TRUE (hidden behind checkbox)'
 Check ([string]$cfg.Range('F16').Value2 -ceq '적용' -and [string]$cfg.Range('G16').Value2 -ceq '적용') '설정 F16/G16 Korean 적용 label'
 Check ($cfg.CheckBoxes('chkConservative').Value -eq 1 -and $cfg.CheckBoxes('chkConservative').LinkedCell -ceq '$B$15') 'chkConservative checked & linked to $B$15'
 Check ([string]$cfg.Range('B16').Value2 -ceq '정상' -and [string]$cfg.Range('B17').Value2 -ceq '정상' -and [string]$cfg.Range('B18').Value2 -ceq '정상') '설정 B16:B18 정상'
 Check ($cfg.Range('B19').Value2 -eq 2027) '설정 B19=2027'
 Check ($null -ne $cfg.Shapes.Item('btnRegenerate') -and $null -ne $cfg.Shapes.Item('btnImportInsarang') -and $null -ne $cfg.Shapes.Item('chkConservative')) 'buttons & checkbox exist'
 Check ($xl.Run("'$($wb.Name)'!V34SelfTestPreviewForm")) 'V34ImportPreviewForm loads, initializes, scrolls, unloads cleanly'
 Check ([string]$led.Range('A2').Value2 -ceq '구내식당(예시)' -and [string]$led.Range('A3').Value2 -ceq '인근식당(예시)' -and $null -eq $led.Range('A4').Value2) '급량 generic sample vendors'
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32};$activeLast=if($m -eq 2){29}else{$last}
  Check ([string]$sh.Range('E1').Value2 -ceq '추가제외') "${m}월 E1=추가제외"
  Check ([string]$sh.Range('I1').Value2 -ceq '급량조정') "${m}월 I1=급량조정"
  Check ([string]$sh.Range('J1').Value2 -ceq '비고' -and [string]$sh.Range('K1').Value2 -ceq '급량사용' -and [string]$sh.Range('L1').Value2 -ceq '사용금액') "${m}월 J/K/L headers"
  Check (-not $sh.Range('E2').HasFormula -and $null -eq $sh.Range('E2').Value2) "${m}월 E2 blank"
  Check (-not $sh.Range("E$last").HasFormula -and $null -eq $sh.Range("E$last").Value2) "${m}월 E$last blank"
  Check ($null -eq $sh.Range('I2').Value2 -and $null -eq $sh.Range("I$last").Value2) "${m}월 I blank"
  Check ($sh.Range("I$activeLast").Borders.Item(9).LineStyle -eq 1) "${m}월 I$activeLast bottom border intact"
  foreach($edge in 7,8,9,11){
   $kb=$sh.Range('K1:L1').Borders.Item($edge)
   Check ($kb.LineStyle -eq 1 -and $kb.Weight -eq 2 -and $kb.Color -eq 0) "${m}월 K1:L1 thin black border edge=$edge"
  }
  Check ($sh.Range('L1').Borders.Item(10).LineStyle -eq 1 -and $sh.Range('L1').Borders.Item(10).Weight -eq -4138 -and $sh.Range('L1').Borders.Item(10).Color -eq 0) "${m}월 L1 right medium border intact"
  for($r=$last+1;$r -le $last+4;$r++){
   $ic=$sh.Cells.Item($r,9)
   Check ($ic.Interior.Pattern -eq -4142 -and $ic.Style.Name -eq 'Normal') "${m}월 I$r no style/fill bleed"
  }
 }
 Check ($cfg.Range('H10:K16').Borders.Item(9).LineStyle -eq -4142 -and $cfg.Range('H10:K16').Borders.Item(10).LineStyle -eq -4142) '설정 H10:K16 no stray bottom/right border'
 Check ([Math]::Abs([double]$cfg.Rows.Item(59).RowHeight - 23) -lt 0.1) '설정 R59 height=23 matches other section headers'

 # 2. V33AppearanceDamaged must be False on all canonical input ranges
 foreach($r in 1..15){Check (-not $xl.Run('V33AppearanceDamaged',$cfg,$cfg.Range("B$r"))) "설정!B$r not damaged"}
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

 # 4. Improvement #3: Configurable meal cutoffs (B13/B14) + B15 보수적 기준시각 (±1m) + I 급량조정
 $cfg.Range('B13').Value2=730;$cfg.Range('B14').Value2=2000
 Near $cfg.Range('B13').Value2 (7.5/24) 'B13 730->07:30'
 Near $cfg.Range('B14').Value2 (20/24) 'B14 2000->20:00'
 $cfg.Range('B13').Value2=2030;Near $cfg.Range('B13').Value2 (7.5/24) 'B13>B14 rejected'
 $m1.Range('C5').Value2=730;$m1.Range('D5').Value2=2000
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 0) 'B15=TRUE: 07:30~20:00 with 07:30/20:00 cutoffs => 0 meals (needs 07:29/20:01)'
 $m1.Range('C5').Value2=729;$m1.Range('D5').Value2=2001
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) 'B15=TRUE: 07:29~20:01 with 07:30/20:00 cutoffs => 2 meals'
 $cfg.Range('B13').Value2=800;$cfg.Range('B14').Value2=1900
 $m1.Range('C5').Value2=800;$m1.Range('D5').Value2=1900
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 0) 'B15=TRUE: 08:00~19:00 => 0 meals (conservative 07:59/19:01)'
 $m1.Range('C5').Value2=759;$m1.Range('D5').Value2=1901
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) 'B15=TRUE: 07:59~19:01 => 2 meals'
 # Toggle checkbox OFF (B15=FALSE) -> exact 08:00/19:00 meals restored
 $cfg.Range('B15').Value2=$false
 Check ($cfg.CheckBoxes('chkConservative').Value -eq -4146) 'B15=FALSE syncs chkConservative unchecked'
 $m1.Range('C5').Value2=800;$m1.Range('D5').Value2=1900
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) 'B15=FALSE: 08:00~19:00 => 2 meals'
 # Restore B15=TRUE and set 07:59~19:30 for I 급량조정 dropdown tests
 $cfg.Range('B15').Value2=$true
 Check ($cfg.CheckBoxes('chkConservative').Value -eq 1) 'B15=TRUE syncs chkConservative checked'
 $m1.Range('C5').Value2=759;$m1.Range('D5').Value2=1930
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) 'B15=TRUE: 07:59~19:30 => 2 meals'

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

 # No amber CF warning: E>0 crossing cutoff keeps normal background (no orange clutter)
 $m1.Range('C5').Value2=745;$m1.Range('D5').Value2=1915;$m1.Range('E5').Value2=30
 $amber=0xCCF2FF
 Check ($m1.Range('G5').DisplayFormat.Interior.Color -ne $amber -and $m1.Range('H5').DisplayFormat.Interior.Color -ne $amber -and $m1.Range('I5').DisplayFormat.Interior.Color -ne $amber) 'no amber warning CF on G/H/I'
 $m1.Range('C5:E5,I5').ClearContents()|Out-Null

 # Shifted K/L ledger link still works
 $vendor=[string]$led.Range('A2').Value2
 $m1.Range('K5').Value2=$vendor;$m1.Range('L5').Value2=9000
 Near $led.Range('O2').Value2 9000 'shifted K/L -> 급량!O2=9000'
 $m1.Range('K5:L5').ClearContents()|Out-Null

 # Non-field preset paste G2:G16 -> B1 starting from UNCHECKED B15=FALSE + immediate 3월 M1:N9 formatting + B15 checkbox sync
 $cfg.Activate()
 $cfg.CheckBoxes('chkConservative').Value=-4146
 $xl.Run("'$($wb.Name)'!V34OnConservativeToggle")|Out-Null
 Check ($cfg.Range('B15').Value2 -eq $false -and $cfg.CheckBoxes('chkConservative').Value -eq -4146) 'pre-paste B15=FALSE & checkbox OFF'
 $cfg.Range('G2:G16').Copy()|Out-Null
 $cfg.Range('B1').PasteSpecial(-4104)|Out-Null
 $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null
 Check ($cfg.Range('B15').Value2 -eq $true -and $cfg.Range('B15').NumberFormat -ceq ';;;' -and $cfg.CheckBoxes('chkConservative').Value -eq 1 -and $cfg.CheckBoxes('chkConservative').LinkedCell -ceq '$B$15') 'G2:G16 paste from OFF restores B15=TRUE, hidden fmt, checkbox ON & linked'
 $m3.Activate()
 Check ($m3.Range('N1').Text -eq '177') "3월 N1 formatted (actual=$($m3.Range('N1').Text))"
 Check ($m3.Range('N5').Text -eq '30:00') "3월 N5 formatted (actual=$($m3.Range('N5').Text))"
 Check ($m3.Range('N9').Text -eq '10:00') "3월 N9 formatted (actual=$($m3.Range('N9').Text))"
 # Non-field with B15=TRUE (conservative 07:59/19:01):
 # 08:00~19:30 -> AM 08:00 NOT <= 07:59 => AM excluded, PM 90m-60m = 0:30, G=0, H=1
 $m1.Range('C5').Value2=800;$m1.Range('D5').Value2=1930
 Near $m1.Range('F5').Value2 (0.5/24) '비현업 B15=TRUE 800~1930 => 0:30 (AM 08:00 excluded)'
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 1) '비현업 B15=TRUE 800~1930 => G=0, H=1'
 # 07:59~19:30 -> AM 61m + PM 90m - 60m = 1:31, G=1, H=1
 $m1.Range('C5').Value2=759
 Near $m1.Range('F5').Value2 (91/1440) '비현업 B15=TRUE 759~1930 => 1:31'
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 1) '비현업 B15=TRUE 759~1930 => G=1, H=1'
 # 09:00~19:00 vs 09:00~19:01 with B15=TRUE
 $m1.Range('C5').Value2=900;$m1.Range('D5').Value2=1900
 Near $m1.Range('F5').Value2 0 '비현업 B15=TRUE 900~1900 => 0:00'
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 0) '비현업 B15=TRUE 900~1900 => G=0, H=0'
 $m1.Range('D5').Value2=1901
 Near $m1.Range('F5').Value2 (1/1440) '비현업 B15=TRUE 900~1901 => 0:01'
 Check ($m1.Range('G5').Value2 -eq 0 -and $m1.Range('H5').Value2 -eq 1) '비현업 B15=TRUE 900~1901 => G=0, H=1'
 # Non-field with B15=FALSE (exact 08:00/19:00): 08:00~19:30 + I=오후제외 => F=1:30, G=1, H=0, F33=11:30
 $cfg.Range('B15').Value2=$false
 $m1.Range('C5').Value2=800;$m1.Range('D5').Value2=1930;$m1.Range('I5').Value2='오후제외'
 Near $m1.Range('F5').Value2 (1.5/24) '비현업 B15=FALSE 800~1930 => 1:30'
 Check ($m1.Range('G5').Value2 -eq 1 -and $m1.Range('H5').Value2 -eq 0) '비현업 B15=FALSE 800~1930 I=오후제외 => G=1, H=0'
 Near $m1.Range('F33').Value2 (11.5/24) '비현업 monthly raw=11:30'
 # Custom B13=07:30, B14=19:30 governs non-field OT both when B15=FALSE (07:30/19:30) and B15=TRUE (07:29/19:31)
 $m1.Range('I5').ClearContents()|Out-Null
 $cfg.Range('B13').Value2=730;$cfg.Range('B14').Value2=1930
 $m1.Range('C5').Value2=731;$m1.Range('D5').Value2=1929
 Near $m1.Range('F5').Value2 0 '비현업 B15=FALSE B13=07:30 B14=19:30 on 07:31~19:29 => 0:00'
 $m1.Range('C5').Value2=730;$m1.Range('D5').Value2=1930
 Near $m1.Range('F5').Value2 (2/24) '비현업 B15=FALSE B13=07:30 B14=19:30 on 07:30~19:30 => 2:00 (90+90-60)'
 $cfg.Range('B15').Value2=$true
 Near $m1.Range('F5').Value2 0 '비현업 B15=TRUE B13=07:30 B14=19:30 on 07:30~19:30 => 0:00 (needs 07:29/19:31)'
 $m1.Range('C5').Value2=729;$m1.Range('D5').Value2=1931
 Near $m1.Range('F5').Value2 (122/1440) '비현업 B15=TRUE B13=07:30 B14=19:30 on 07:29~19:31 => 2:02'
 $cfg.Range('B13').Value2=800;$cfg.Range('B14').Value2=1900;$cfg.Range('B15').Value2=$false
 # Holiday B6=아니오: I dropdown allows ONLY 모두제외 (rejects 오전제외/오후제외)
 Check ($m1.Range('I2').Validation.Formula1 -ceq '모두제외') 'holiday 1월!I2 DV is 모두제외 only'
 Check ($m1.Range('I5').Validation.Formula1 -ceq '오전제외,오후제외,모두제외') 'weekday 1월!I5 DV has 3 options'
 $m1.Range('C2').Value2=900;$m1.Range('D2').Value2=1200
 Check ($m1.Range('G2').Value2 -eq 1) '휴일 900~1200 meal=1'
 $m1.Range('I2').Value2='오전제외'
 Check ([string]::IsNullOrEmpty([string]$m1.Range('I2').Value2) -and $m1.Range('G2').Value2 -eq 1) '휴일 I=오전제외 rejected & rolled back'
 $m1.Range('I2').Value2='오후제외'
 Check ([string]::IsNullOrEmpty([string]$m1.Range('I2').Value2) -and $m1.Range('G2').Value2 -eq 1) '휴일 I=오후제외 rejected & rolled back'
 $m1.Range('I2').Value2='모두제외'
 Check ([string]$m1.Range('I2').Value2 -ceq '모두제외' -and $m1.Range('G2').Value2 -eq 0) '휴일 900~1200 I=모두제외 => meal=0'
 # Flipping weekday B5->휴일 clears 오전제외 and switches I5 DV to 모두제외; flipping back restores 3 options
 $m1.Range('I5').Value2='오전제외'
 $m1.Range('B5').Value2='휴일'
 Check ($null -eq $m1.Range('I5').Value2 -and $m1.Range('I5').Validation.Formula1 -ceq '모두제외') 'B5->휴일 clears 오전제외 & updates I5 DV to 모두제외'
 $m1.Range('B5').Value2='평일'
 Check ($m1.Range('I5').Validation.Formula1 -ceq '오전제외,오후제외,모두제외') 'B5->평일 restores I5 DV to 3 options'
 # Weekday meal clamping to recognized window [B4, B5]
 $cfg.Range('B5').Value2=1830;$m1.Range('C5').Value2=900;$m1.Range('D5').Value2=1930
 Near $m1.Range('F5').Value2 0 'B5=18:30 clamps F=0'
 Check ($m1.Range('H5').Value2 -eq 0) 'B5=18:30 clamps afternoon meal H=0'
 $cfg.Range('B5').Value2=2300;$cfg.Range('B4').Value2=830;$m1.Range('C5').Value2=700;$m1.Range('D5').Value2=1800
 Near $m1.Range('F5').Value2 0 'B4=08:30 clamps F=0'
 Check ($m1.Range('G5').Value2 -eq 0) 'B4=08:30 clamps morning meal G=0'
 $cfg.Range('B4').Value2=600;$m1.Range('C5').Value2=400;$m1.Range('D5').Value2=500
 Check ($m1.Range('G5').Value2 -eq 0) 'work 04:00~05:00 before B4=06:00 => G=0'
 $m1.Range('C5:D5').ClearContents()|Out-Null
 $m1.Range('C5').Value2=2310;$m1.Range('D5').Value2=2350
 Check ($m1.Range('H5').Value2 -eq 0) 'work 23:10~23:50 after B5=23:00 => H=0'
 # Immediate rollback of header row A1:L1 and summary labels E33:E36, G33:G36
 $m1.Range('I1').Value2='훼손테스트'
 Check ([string]$m1.Range('I1').Value2 -ceq '급량조정') '1월!I1 immediate rollback'
 $m1.Range('B1').Value2='훼손테스트'
 Check ([string]$m1.Range('B1').Value2 -ceq '휴일여부') '1월!B1 immediate rollback'
 $m1.Range('E33').Value2='훼손테스트'
 Check ([string]$m1.Range('E33').Value2 -ceq '인정초근') '1월!E33 immediate rollback'
 $m1.Range('G33').Value2='훼손테스트'
 Check ([string]$m1.Range('G33').Value2 -ceq '인정급량') '1월!G33 immediate rollback'
 $m1.Range('E36').Value2='훼손테스트'
 Check ([string]$m1.Range('E36').Formula -ceq '=IF(설정!$B$6="예","휴근","")') '1월!E36 formula immediate rollback'
 Check ($xl.Run('V33LayoutIntact',$m1,1)) '1월 V33LayoutIntact remains True after label edits'
 # Korean text normalization on B15 (미적용 -> FALSE, 적용 -> TRUE, invalid -> rollback with checkbox synced)
 $cfg.Range('B15').Value2='미적용'
 Check ($cfg.Range('B15').Value2 -eq $false -and $cfg.CheckBoxes('chkConservative').Value -eq -4146) 'B15 미적용 -> FALSE'
 $cfg.Range('B15').Value2='적용'
 Check ($cfg.Range('B15').Value2 -eq $true -and $cfg.CheckBoxes('chkConservative').Value -eq 1) 'B15 적용 -> TRUE'
 $cfg.Range('B15').Value2='잘못된값'
 Check ($cfg.Range('B15').Value2 -eq $true -and $cfg.Range('B15').NumberFormat -ceq ';;;' -and $cfg.CheckBoxes('chkConservative').Value -eq 1) 'B15 invalid value rolls back & keeps checkbox ON'
 $m1.Range('C2:E2,I2,C5:E5,I5').ClearContents()|Out-Null

 # Restore 현업 preset F2:F16 -> B1 for Improvement #4 test
 $cfg.Activate()
 $cfg.Range('F2:F16').Copy()|Out-Null
 $cfg.Range('B1').PasteSpecial(-4104)|Out-Null
 $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null
 Check ($cfg.Range('B15').Value2 -eq $true -and $cfg.CheckBoxes('chkConservative').Value -eq 1) 'F2:F16 paste restores B15=TRUE'

 # 5. Improvement #4: Insarang preview (18+ rows no truncation), status allowlist, E converted overwrite, future plan untouched
 $tmpIns=Join-Path ([IO.Path]::GetTempPath()) ("insarang_synth_" + [Guid]::NewGuid().ToString('N') + ".xlsx")
 $fw=$xl.Workbooks.Add();$fs=$fw.Worksheets.Item(1)
 $hdrs=@('0','No.','근무일자','부서','직급','고유식별번호','성명','생년월일','근무형태','현업여부','휴일구분','자료구분','결재상태','출근(기본)','퇴근(기본)','출근(신청)','퇴근(신청)','출근(실제)','퇴근(실제)','총초과(분)','제외(분)','수당시간(분)','c23','c24','c25','c26','c27','c28','c29','근무내역')
 for($c=1;$c -le 30;$c++){$fs.Cells.Item(1,$c).Value2=$hdrs[$c-1]}
 $synth=@(
  # 2027-08-01 (Sun, holiday duty) 사전/확인/정산
  @('','1','2027-08-01','부서A','직급A','EMP001','테스터A','01/01','정규','현업','휴일','사전','결재완료','09:00','18:00','09:00','19:00','00:00','00:00','600','0','0','','','','','','','','[휴일근무]업무'),
  @('','2','2027-08-01','부서A','직급A','EMP001','테스터A','01/01','정규','현업','휴일','확인','결재완료','09:00','18:00','09:00','19:00','08:55','18:04','544','0','0','','','','','','','','[휴일근무]업무'),
  @('','3','2027-08-01','부서A','직급A','EMP001','테스터A','01/01','정규','현업','휴일','정산','처리','09:00','18:00','09:00','19:00','08:57','18:04','544','0','0','','','','','','','','[휴일근무]업무')
 )
 # Add 17 weekday rows (8/02..8/11, 8/13..8/17, 8/18 clamped, 8/19 excl=30) => 18 valid dates total (skipping 8/12 for in-range missing test!)
 $no=4
 foreach($day in @(2,3,4,5,6,7,8,9,10,11,13,14,15,16,17)){
  $dt='2027-08-' + $day.ToString('00')
  $st=if($day -eq 17){'결재진행'}else{'결재완료'}
  $kd=if($day -eq 17){'확인'}else{'정산'}
  $ap=if($day -eq 17){'결재진행'}else{'처리'}
  $synth+=,@('',"$no",$dt,'부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일',$kd,$ap,'09:00','18:00','04:00','22:00','06:30','19:30','180','0','180','','','','','','','','업무')
  $no++
 }
 # 2027-08-18 clamped (req 09:00~22:00, act 04:54~20:06, excl=0)
 $synth+=,@('',"$no",'2027-08-18','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','정산','처리','09:00','18:00','09:00','22:00','04:54','20:06','126','0','126','','','','','','','','점검업무');$no++
 # 2027-08-19 extra excl 30m (확인 + 결재완료)
 $synth+=,@('',"$no",'2027-08-19','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','확인','결재완료','09:00','18:00','04:00','22:00','06:00','20:00','300','30','270','','','','','','','','점검업무');$no++
 # 2027-08-20 rejected & 2027-08-21 작성중 & 2027-08-22 미상신 -> ALL MUST BE EXCLUDED by allowlist!
 $synth+=,@('',"$no",'2027-08-20','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','확인','반려','09:00','18:00','04:00','22:00','06:00','20:00','300','0','0','','','','','','','','반려건');$no++
 $synth+=,@('',"$no",'2027-08-21','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','확인','작성중','09:00','18:00','04:00','22:00','06:00','20:00','300','0','0','','','','','','','','작성중건');$no++
 $synth+=,@('',"$no",'2027-08-22','부서A','직급A','EMP001','테스터A','01/01','정규','현업','평일','확인','미상신','09:00','18:00','04:00','22:00','06:00','20:00','300','0','0','','','','','','','','미상신건');$no++
 # 2027-08-23 other employee EMP002 -> MUST filter out
 $synth+=,@('',"$no",'2027-08-23','부서A','직급A','EMP002','테스터B','02/02','정규','현업','평일','정산','처리','09:00','18:00','04:00','22:00','06:00','20:00','300','0','300','','','','','','','','다른직원')
 for($i=0;$i -lt $synth.Count;$i++){
  for($c=1;$c -le 30;$c++){$fs.Cells.Item($i+2,$c).NumberFormat='@';$fs.Cells.Item($i+2,$c).Value2=$synth[$i][$c-1]}
 }
 $fw.SaveAs($tmpIns,51);$fw.Close($false)

 # Pre-fill 18 days (8/01..8/11, 8/13..8/19) with different planned times + 8/12 (in-range missing) + 8/30 (Mon future plan after maxDate 8/19!)
 foreach($day in @(1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,30)){
  $r=$day+1;$m8.Cells.Item($r,3).Value2=700;$m8.Cells.Item($r,4).Value2=1900
 }
 # Set pre-existing E=00:15, I=오후제외, J=기존메모유지 on 8/18 (row 19), and E=00:45 on 8/19 (row 20)
 $m8.Range('E19').Value2=15;$m8.Range('I19').Value2='오후제외';$m8.Range('J19').Value2='기존메모유지'
 $m8.Range('E20').Value2=45

 # Verify 1:1 preview lists ALL 18 changed rows (no 15-row truncation!), shows range, flags 8/12, NEVER mentions 8/30!
 $prev=[string]$xl.Run("'$($wb.Name)'!V34PreviewInsarangCore",$tmpIns,'EMP001|테스터A',$true,$true,$false)
 Check ($prev.Contains('불러온 기간: 2027-08-01 ~ 2027-08-19')) "preview date range ($prev)"
 Check ($prev.Contains('기존값 변경 내역 - 전체 18건')) "preview shows all 18 changed rows"
 Check ($prev.Contains('1. 8/01') -and $prev.Contains('18. 8/19')) "preview includes row 1 through row 18 without truncation"
 Check ($prev.Contains('[제외:00:15]') -and $prev.Contains('[제외:없음]')) "preview shows 8/18 E diff 00:15->없음"
 Check ($prev.Contains('[제외:00:45]') -and $prev.Contains('[제외:00:30]')) "preview shows 8/19 E diff 00:45->00:30"
 Check ($prev.Contains('확인 필요(불러온 기간 내 엑셀에만 출퇴근 존재): 1건 (8/12)')) "preview flags in-range missing 8/12"
 Check (-not $prev.Contains('8/30')) "preview does NOT mention future plan 8/30"

 # Now apply overwrite -> C, D, E(converted), B updated; I, J, K:L & future 8/30 preserved!
 $sum=[string]$xl.Run("'$($wb.Name)'!V34ImportInsarangCore",$tmpIns,'EMP001|테스터A','overwrite',$true,$true,$false)
 Check ($sum.Contains('불러온 기간: 2027-08-01 ~ 2027-08-19')) "summary date range"
 Check ($sum.Contains('평일 반영: 17건 / 휴일 반영: 1건')) "summary includes 확인+결재진행 8/17 and excludes 반려/작성중/미상신"
 Check (-not $sum.Contains('8/30')) "summary does NOT mention future plan 8/30"
 Check ($m8.Range('F36').Value2 -eq 1) 'insarang 8/1 holiday duty=1'
 Near $m8.Range('C18').Value2 (6.5/24) 'insarang imported 확인+결재진행 8/17'
 Near $m8.Range('C19').Value2 (9/24) 'insarang 8/18 C clamped to 09:00'
 Near $m8.Range('D19').Value2 (1206/1440) 'insarang 8/18 D=20:06'
 Check ($null -eq $m8.Range('E19').Value2) 'insarang overwrote E19=00:15 -> blank (converted 0)'
 Check ([string]$m8.Range('I19').Value2 -ceq '오후제외') 'insarang preserved I19=오후제외'
 Check ([string]$m8.Range('J19').Value2 -ceq '기존메모유지') 'insarang preserved J19=기존메모유지'
 Near $m8.Range('F19').Value2 (1/24) 'insarang 8/18 F=1:00'
 Check ($m8.Range('G19').Value2 -eq 0 -and $m8.Range('H19').Value2 -eq 0) 'insarang 8/18 G=0, H=0 with preserved I19=오후제외'
 Near $m8.Range('E20').Value2 (30/1440) 'insarang overwrote E20=00:45 -> 00:30'
 Check ($null -eq $m8.Range('C21').Value2 -and $null -eq $m8.Range('C22').Value2 -and $null -eq $m8.Range('C23').Value2) 'insarang excluded 반려/작성중/미상신 8/20..8/22'
 Check ($null -eq $m8.Range('C24').Value2) 'insarang filtered out EMP002 8/23'
 Near $m8.Range('C31').Value2 (7/24) 'future plan 8/30 C preserved'
 Near $m8.Range('D31').Value2 (19/24) 'future plan 8/30 D preserved'

 # Verify non-field (B12=아니오) weekday 제외(분)-60 conversion (60->blank, 90->00:30) and holiday 그대로 (60->01:00)
 # Also verify [버그-1] 현업 evening-only (18:00~22:00) & morning-only (06:00~09:00) clamping preserves 09:00~18:00 regular shift,
 # and [UX-1] incomplete holiday duty (09:15~17:30) warning, and [UX-2] E-only row filled in fill mode!
 $tmpEdge=Join-Path ([IO.Path]::GetTempPath()) ("insarang_edge_" + [Guid]::NewGuid().ToString('N') + ".xlsx")
 $fwe=$xl.Workbooks.Add();$fse=$fwe.Worksheets.Item(1)
 for($c=1;$c -le 30;$c++){$fse.Cells.Item(1,$c).Value2=$hdrs[$c-1]}
 $edgeRows=@(
  @('','1','2027-07-05','부서','직급','E1','테스터','01/01','정규','현업','평일','정산','처리','09:00','18:00','18:00','22:00','08:55','20:06','126','0','126','','','','','','','','오후만신청'),
  @('','2','2027-07-06','부서','직급','E1','테스터','01/01','정규','현업','평일','정산','처리','09:00','18:00','06:00','09:00','06:30','18:05','150','0','150','','','','','','','','오전만신청'),
  @('','3','2027-07-04','부서','직급','E1','테스터','01/01','정규','현업','휴일','정산','처리','09:00','18:00','09:00','18:00','09:15','17:30','495','0','0','','','','','','','','[휴일근무]미충족'),
  @('','4','2027-07-07','부서','직급','E1','테스터','01/01','시차출퇴근','현업','평일','정산','처리','08:00','17:00','06:00','21:00','06:30','19:30','180','0','180','','','','','','','','시차출퇴근테스트')
 )
 for($i=0;$i -lt $edgeRows.Count;$i++){for($c=1;$c -le 30;$c++){$fse.Cells.Item($i+2,$c).NumberFormat='@';$fse.Cells.Item($i+2,$c).Value2=$edgeRows[$i][$c-1]}}
 $fwe.SaveAs($tmpEdge,51);$fwe.Close($false)
 $m7=$wb.Worksheets.Item('7월')
 $m7.Range('E6').Value2=0 # E-only 00:00 with blank C/D -> fill mode must STILL fill 7/05!
 $prevEdge=[string]$xl.Run("'$($wb.Name)'!V34PreviewInsarangCore",$tmpEdge,'',$true,$true,$false)
 Check ($prevEdge.Contains('09:00~18:00 외 근무형태(시차·유연근무 등) 1건 감지 (7/07) - 본 계산기는')) "preview warns on non-standard flextime shift without mojibake ($prevEdge)"
 $sumEdge=[string]$xl.Run("'$($wb.Name)'!V34ImportInsarangCore",$tmpEdge,'','fill',$true,$true,$false)
 Check ($sumEdge.Contains('09:00~18:00 외 근무형태(시차·유연근무 등) 1건 감지 (7/07) - 본 계산기는')) "summary warns on non-standard flextime shift without mojibake ($sumEdge)"
 Near $m7.Range('C6').Value2 (9/24) '[버그-1] 현업 오후만신청 C clamped to 09:00 (not 18:00)'
 Near $m7.Range('D6').Value2 (1206/1440) '[버그-1] 현업 오후만신청 D=20:06'
 Near $m7.Range('F6').Value2 (1/24) '[버그-1] 현업 오후만신청 F=1:00'
 Near $m7.Range('C7').Value2 (6.5/24) '[버그-1] 현업 오전만신청 C=06:30'
 Near $m7.Range('D7').Value2 (18/24) '[버그-1] 현업 오전만신청 D clamped to 18:00 (not 09:00)'
 Near $m7.Range('F7').Value2 (1.5/24) '[버그-1] 현업 오전만신청 F=1:30'
 Check ($m7.Range('F36').Value2 -eq 0) '[UX-1] incomplete holiday 09:15~17:30 excluded from 휴근'
 Check ($sumEdge.Contains('휴일근무(09:00~18:00) 미충족으로 휴근 제외 1건 (7/4)')) "[UX-1] summary notes incomplete holiday ($sumEdge)"
 # Undo (Ctrl+Z) entire Insarang batch import in one step & Redo (Ctrl+Y)!
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 Check ($null -eq $m7.Range('C6').Value2 -and $null -eq $m7.Range('C7').Value2 -and $null -eq $m7.Range('C8').Value2) 'Ctrl+Z undone entire Insarang batch import'
 $xl.Run("'$($wb.Name)'!V34RedoLast")|Out-Null
 Near $m7.Range('C6').Value2 (9/24) 'Ctrl+Y redone Insarang batch import'
 Remove-Item -LiteralPath $tmpEdge -Force -ErrorAction SilentlyContinue

 $tmpNf=Join-Path ([IO.Path]::GetTempPath()) ("insarang_nf_" + [Guid]::NewGuid().ToString('N') + ".xlsx")
 $fw2=$xl.Workbooks.Add();$fs2=$fw2.Worksheets.Item(1)
 for($c=1;$c -le 30;$c++){$fs2.Cells.Item(1,$c).Value2=$hdrs[$c-1]}
 $nfRows=@(
  @('','1','2027-09-01','부서B','직급B','EMP009','비현업','01/01','정규','비현업','평일','정산','처리','09:00','18:00','06:00','23:00','08:00','19:30','150','60','90','','','','','','','','기본60만'),
  @('','2','2027-09-02','부서B','직급B','EMP009','비현업','01/01','정규','비현업','평일','정산','처리','09:00','18:00','06:00','23:00','08:00','20:00','180','90','90','','','','','','','','기본60+추가30'),
  @('','3','2027-09-04','부서B','직급B','EMP009','비현업','01/01','정규','비현업','휴일','정산','처리','09:00','18:00','09:00','15:00','09:00','15:00','360','60','300','','','','','','','','휴일식사60')
 )
 for($i=0;$i -lt $nfRows.Count;$i++){for($c=1;$c -le 30;$c++){$fs2.Cells.Item($i+2,$c).NumberFormat='@';$fs2.Cells.Item($i+2,$c).Value2=$nfRows[$i][$c-1]}}
 $fw2.SaveAs($tmpNf,51);$fw2.Close($false)
 $cfg.Range('B12').Value2='아니오';$cfg.Range('B6').Value2='아니오'
 $m9=$wb.Worksheets.Item('9월')
 $xl.Run("'$($wb.Name)'!V34ImportInsarangCore",$tmpNf,'','overwrite',$true,$true,$false)|Out-Null
 Check ($null -eq $m9.Range('E2').Value2) '비현업 평일 제외60 -> E blank (no double deduction)'
 Near $m9.Range('F2').Value2 (0.5/24) '비현업 B15=TRUE 평일 08:00~19:30 제외60 -> F=0:30 (AM 08:00 conservative)'
 Near $m9.Range('E3').Value2 (30/1440) '비현업 평일 제외90 -> E=00:30'
 Near $m9.Range('F3').Value2 (0.5/24) '비현업 B15=TRUE 평일 08:00~20:00 제외90 -> F=0:30'
 $cfg.Range('B15').Value2=$false
 Near $m9.Range('F2').Value2 (1.5/24) '비현업 B15=FALSE 평일 08:00~19:30 제외60 -> F=1:30'
 Near $m9.Range('F3').Value2 (1.5/24) '비현업 B15=FALSE 평일 08:00~20:00 제외90 -> F=1:30'
 $cfg.Range('B15').Value2=$true
 Near $m9.Range('E5').Value2 (1/24) '비현업 휴일 제외60 -> E=01:00 (not minus 60)'
 Near $m9.Range('F5').Value2 (5/24) '비현업 휴일 09:00~15:00 제외60 -> F=5:00'
 Remove-Item -LiteralPath $tmpNf -Force -ErrorAction SilentlyContinue

 # Verify fill mode skips existing days & already-open Insarang file stays open after preview/import
 $cfg.Range('B12').Value2='예';$cfg.Range('B6').Value2='예'
 $m8.Range('C19').Value2=830
 $openIns=$xl.Workbooks.Open($tmpIns,0,$true)
 $sumFill=[string]$xl.Run("'$($wb.Name)'!V34ImportInsarangCore",$tmpIns,'EMP001|테스터A','fill',$true,$true,$false)
 $stillOpen=$false
 foreach($w in $xl.Workbooks){if($w.FullName -ieq $tmpIns){$stillOpen=$true;break}}
 Check $stillOpen 'already-open Insarang workbook stays open after import'
 $openIns.Close($false);$openIns=$null
 Near $m8.Range('C19').Value2 (8.5/24) 'insarang fill mode kept existing 8/18'
 Check ($sumFill.Contains('기존기록 유지 18건')) "insarang fill skipped 18 existing ($sumFill)"

 # 5b. Multi-step Ctrl+Z (Undo) & Ctrl+Y (Redo) verification across month edits, holiday toggle, settings & ledger
 $m4=$wb.Worksheets.Item('4월')
 $m4.Range('C2').Value2=600
 $m4.Range('D2').Value2=2000
 $m4.Range('I2').Value2='오후제외'
 $m4.Range('B2').Value2='휴일' # clears I2 & flips DV to 모두제외
 Check ($null -eq $m4.Range('I2').Value2 -and $m4.Range('I2').Validation.Formula1 -ceq '모두제외') 'pre-undo 4월 B2->휴일'
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 Check ([string]$m4.Range('B2').Value2 -ceq '평일' -and [string]$m4.Range('I2').Value2 -ceq '오후제외' -and $m4.Range('I2').Validation.Formula1 -ceq '오전제외,오후제외,모두제외') 'Undo 1 restores B2=평일, I2=오후제외 & 3-option DV'
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 Check ([string]::IsNullOrEmpty([string]$m4.Range('I2').Value2)) 'Undo 2 restores I2 blank'
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 Check ($null -eq $m4.Range('D2').Value2) 'Undo 3 restores D2 blank'
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 Check ($null -eq $m4.Range('C2').Value2) 'Undo 4 restores C2 blank'
 $xl.Run("'$($wb.Name)'!V34RedoLast")|Out-Null
 Near $m4.Range('C2').Value2 (6/24) 'Redo 1 restores C2=06:00'
 $xl.Run("'$($wb.Name)'!V34RedoLast")|Out-Null
 Near $m4.Range('D2').Value2 (20/24) 'Redo 2 restores D2=20:00'
 # Settings & checkbox Undo/Redo
 $cfg.Range('B15').Value2=$false
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 Check ($cfg.Range('B15').Value2 -eq $true -and $cfg.CheckBoxes('chkConservative').Value -eq 1) 'Undo restores B15=TRUE & checkbox'
 $xl.Run("'$($wb.Name)'!V34RedoLast")|Out-Null
 Check ($cfg.Range('B15').Value2 -eq $false -and $cfg.CheckBoxes('chkConservative').Value -eq -4146) 'Redo restores B15=FALSE & checkbox'
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 # Ledger fast edit Undo/Redo
 $led.Range('C2').Value2=30000
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null
 Check ($null -eq $led.Range('C2').Value2) 'Undo restores 급량!C2 blank'
 $xl.Run("'$($wb.Name)'!V34RedoLast")|Out-Null
 Near $led.Range('C2').Value2 30000 'Redo restores 급량!C2=30000'
 $xl.Run("'$($wb.Name)'!V34UndoLast")|Out-Null

 # 6. Regeneration to 2028 preserves blank E & I, v3.4 formulas (100% parity), B13:B14, leap 2/29, and ALL 12 months layout intact
 $beforeReset=@{}
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  $cList=@("F2","G2","H2","F$($last+1)","F$($last+2)","F$($last+3)","F$($last+4)","H$($last+1)","H$($last+2)","H$($last+3)","H$($last+4)","E$($last+4)")
  if($m % 3 -eq 0){for($r=1;$r -le 16;$r++){$cList+="M$r";$cList+="N$r"}}else{$cList+="N1";$cList+="N2"}
  foreach($a in $cList){$beforeReset["${m}월!$a"]=[string]$sh.Range($a).Formula}
 }
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
 foreach($k in $beforeReset.Keys){
  $pt=$k -split '!';$after=[string]$wb.Worksheets.Item($pt[0]).Range($pt[1]).Formula
  Check ($after -ceq $beforeReset[$k]) "reset formula parity $k"
 }
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  Check ($xl.Run('V33DatesCanonical',$sh,$m)) "2028 ${m}월 V33DatesCanonical"
  Check ($xl.Run('V33LayoutIntact',$sh,$m)) "2028 ${m}월 V33LayoutIntact"
 }
 Check ($null -eq $m2.Range('E30').Value2 -and $null -eq $m2.Range('I30').Value2) '2028 2/29 E30 & I30 blank'
 # 2028-01-01 is Saturday (휴일), 2028-01-03 is Monday (평일) -> I DV synced to 2028 calendar!
 Check ([string]$m1.Range('B2').Value2 -ceq '휴일' -and $m1.Range('I2').Validation.Formula1 -ceq '모두제외') '2028 1/1 holiday I2 DV=모두제외'
 Check ([string]$m1.Range('B4').Value2 -ceq '평일' -and $m1.Range('I4').Validation.Formula1 -ceq '오전제외,오후제외,모두제외') '2028 1/3 weekday I4 DV=3 options'
 Near $cfg.Range('B13').Value2 (8/24) '2028 reset preserved B13'
 Near $cfg.Range('B14').Value2 (19/24) '2028 reset preserved B14'
 Check ($cfg.Range('B15').Value2 -eq $true -and $cfg.CheckBoxes('chkConservative').Value -eq 1) '2028 reset preserved B15=TRUE'
 $m2.Range('C30').Value2=600;$m2.Range('D30').Value2=2000;$m2.Range('I30').Value2='오후제외'
 Near $m2.Range('F30').Value2 (4/24) '2028 2/29 F30=4:00'
 Check ($m2.Range('G30').Value2 -eq 1 -and $m2.Range('H30').Value2 -eq 0) '2028 2/29 I30=오후제외'

 # 7. Zero text clipping across all non-empty cells in 설정!A1:K60 + verify updated H4/H10/E57/E59
 Check ([string]$cfg.Range('H4').Value2 -like '*F2:F16*' -and [string]$cfg.Range('H10').Value2 -like '*B16:B18*' -and [string]$cfg.Range('H10').Value2 -like '*B19*') '설정 H4/H10 updated to v3.4 cells'
 Check ([string]$cfg.Range('E57').Value2 -like '*날짜 정렬*' -and [string]$cfg.Range('E59').Value2 -ceq '8. 인사랑 가져오기') '설정 E57 restored & E59 section 8 added'
 Check ([string]$cfg.Range('E36').Value2 -like '*기본 1시간 공제 없이*' -and [string]$cfg.Range('E36').Value2 -like '*모두제외*') '설정 E36 holiday deduction & 모두제외 note'
 Check ([string]$cfg.Range('F30').Value2 -like '*휴일은 모두제외*') '설정 F30 holiday 모두제외 note'
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 $seen=New-Object 'System.Collections.Generic.HashSet[string]'
 for($row=1;$row -le 60;$row++){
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
