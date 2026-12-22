#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src).Hash -ine 'bede1175295f01c1c2ff0e75df1d8116ad7d02736319ba445e4d501ac57415ee'){throw 'unexpected source digest'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'};Copy-Item -LiteralPath $src -Destination $dst
function LastRow([int]$m){if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}}
function VbaString([string]$s){return '"'+$s.Replace('"','""')+'"'}
function RGB([int]$r,[int]$g,[int]$b){return $r+256*$g+65536*$b}
function SetV($s,$a,$v){if($v -is [string]){$s.Range($a).Value2=[string]$v}else{$s.Range($a).Value2=[double]$v}}
function Inner([string]$f){return $f.Substring(1)}
function Guarded([string]$guard,[string]$calc){return 'IF('+ $guard +',"설정 오류",'+$calc+')'}
function Ref([int]$m,[string]$a){return "'"+$m+"월'!"+$a}
$xl=$null;$wb=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false;$xl.Calculation=-4135
 $cfg=$wb.Worksheets.Item('설정')
 # Exact user-requested presets. Copy typed values, not stringified times.
 $field=@('기준년도','일일상한(시간)','월상한(시간)','시작시간','종료시간','휴일근무수당','월급량상한','분기초근상한(시간)','분기급량상한','급량분기상한적용','초근분기상한적용')
 $default=@(2027,8,67,(6/24),(20/24),'예',20,177,60,'아니오','아니오')
 $general=@(2027,8,67,(6/24),(23/24),'아니오',20,177,60,'예','아니오')
 for($i=0;$i -lt 11;$i++){SetV $cfg ('B'+($i+1)) $default[$i]}
 $cfg.Range('B1:B15').HorizontalAlignment=-4108
 $cfg.Range('B2:B3,B8').NumberFormat='0'
 $cfg.Range('B14').Formula2=([string]$cfg.Range('B14').Formula2).Replace('B8<=2208','B8<=2208,B8=INT(B8)')
 $dv=$cfg.Range('B8').Validation;$dv.Delete();$dv.Add(1,1,1,0,2208);$dv.IgnoreBlank=$false;$dv.ShowInput=$false;$dv.ShowError=$true;$dv.ErrorTitle='입력 오류';$dv.ErrorMessage='0~2208 정수 시간으로 입력하세요.'
 # New guide alongside existing inputs. Original form-control button is in C1, not touched.
 $guide=$cfg.Range('E1:K31');$guide.UnMerge();$guide.Clear()
 $cfg.Range('E:E').ColumnWidth=24;$cfg.Range('F:G').ColumnWidth=14;$cfg.Range('H:H').ColumnWidth=12;$cfg.Range('I:J').ColumnWidth=10;$cfg.Range('K:K').ColumnWidth=30
 $guide.Font.Name='맑은 고딕';$guide.Font.Size=10;$guide.VerticalAlignment=-4108
 $guide.Interior.Pattern=-4142;$guide.Borders.LineStyle=-4142
 SetV $cfg 'E1' '설정 항목';SetV $cfg 'F1' '현업 기본값';SetV $cfg 'G1' '일반 예시'
 $cfg.Range('H1:K1').Merge();SetV $cfg 'H1' '복사 및 적용 방법'
 $cfg.Range('E1:K1').Interior.Color=(RGB 58 76 92);$cfg.Range('E1:K1').Font.Color=(RGB 255 255 255);$cfg.Range('E1:K1').Font.Bold=$true;$cfg.Range('E1:K1').HorizontalAlignment=-4108
 # Source columns have exactly the B1:B11 types and formats, including adjusted validation.
 $cfg.Range('B1:B11').Copy($cfg.Range('F2:F12'));$cfg.Range('B1:B11').Copy($cfg.Range('G2:G12'))
 $xl.CutCopyMode=0
 for($i=0;$i -lt 11;$i++){
  $r=$i+2;SetV $cfg ('E'+$r) $field[$i];SetV $cfg ('F'+$r) $default[$i];SetV $cfg ('G'+$r) $general[$i]
 }
 $cfg.Range('E2:E12').Interior.Color=(RGB 235 240 245)
 $cfg.Range('F2:G12').Interior.Color=(RGB 251 248 229);$cfg.Range('F2:G12').HorizontalAlignment=-4108
 $cfg.Range('F2:G12').Font.Color=(RGB 35 48 61);$cfg.Range('F2:G12').Font.Bold=$true
 # Ensure all example dropdowns and validations remain position-relative for a normal paste.
 $cfg.Range('H2:K3').Merge();SetV $cfg 'H2' '현업: F2:F12를 복사하여 B1:B11에 값으로 붙여넣기.'
 $cfg.Range('H4:K5').Merge();SetV $cfg 'H4' '비현업: G2:G12를 복사하여 B1:B11에 값으로 붙여넣기.'
 $cfg.Range('H6:K7').Merge();SetV $cfg 'H6' '기준년도가 다르면 먼저 B1만 변경하여 재생성한 후 해당 연도의 B2:B11 설정을 적용합니다.'
 $cfg.Range('H8:K9').Merge();SetV $cfg 'H8' '소속 부서의 실제 상한과 인정시간에 맞게 B2:B11을 조정하세요. 시간 상한은 정수 시간입니다.'
 $cfg.Range('H10:K12').Merge();SetV $cfg 'H10' 'B12:B15는 설정 상태 및 생성년도를 확인하는 셀입니다. 직접 수정하지 않습니다.'
 $cfg.Range('H2:K12').WrapText=$true;$cfg.Range('H2:K12').HorizontalAlignment=-4131;$cfg.Range('H2:K12').Font.Color=(RGB 35 48 61)
 $notes=@(
  @('사용설명서 (v3.3)',1),
  @('1. 파일 실행 및 연도 변경',1),
  @('다운로드한 파일을 우클릭해 속성 > 일반 > 차단 해제를 선택하고 확인합니다. Excel에서 매크로를 허용합니다.',0),
  @('B1의 기준년도를 변경하거나 재생성 버튼을 누르면 초기화 경고가 표시됩니다. 예를 누르면 월별 기록 및 장부 금액·비고가 초기화되고 사용처와 상한 설정은 유지됩니다.',0),
  @('2027년의 주말 및 공휴일은 자동 지정됩니다. 그 외 연도는 주말만 자동 지정되므로 공휴일은 각 월 B열에서 직접 변경합니다.',0),
  @('2. 초과근무 및 휴일근무수당',1),
  @('각 월 C/D열에는 출퇴근시간을 HH:MM으로 입력합니다. 초는 허용하지 않으며 자정 경과 근무는 계산하지 않습니다.',0),
  @('E열 제외시간 기본값은 평일 1:00, 휴일 0:00입니다. 날짜별 수정이 가능하며 평일/휴일 구분 변경 시 기본값으로 복원됩니다.',0),
  @('평일 초근은 인정시간 내 근무시간에서 9시간과 제외시간을 차감하고 일일상한을 적용합니다. 일일상한 4시간이면 평일 08:00~08:59 출근은 09:00, 18:01~19:00 퇴근은 18:00으로 보정합니다.',0),
  @('휴일근무수당 예: 휴일 초근·급량은 0이며 출근시간을 입력한 휴일은 휴근으로 집계합니다. 아니오: 휴일 인정시간에서 제외시간을 차감하여 초근을 계산합니다.',0),
  @('월상한을 항상 적용하며 초근 분기상한이 예이면 분기잔여시간도 적용합니다. 월별 발생·인정·미달·초과를 확인합니다.',0),
  @('3. 급량 및 사용처 장부',1),
  @('평일 오전 급량은 출근 07:59까지, 오후 급량은 퇴근 19:01부터 각 1개입니다. 휴일근무수당 아니오인 휴일은 인정 초근 1:01 이상일 때 1개입니다.',0),
  @('급량 월상한은 항상 적용합니다. 급량 분기상한이 예이면 분기잔여도 적용합니다. 월상한을 초과한 발생분은 분기 상한에 중복 합산하지 않습니다.',0),
  @('급량 시트에 사용처와 이월금·월별 신청금액을 등록합니다. 각 월 J열 사용처를 먼저 선택하고 K열에 사용금액을 입력합니다. 잔여금은 급량 P열에서 확인합니다.',0),
  @('4. 표시 및 입력 오류',1),
  @('3·6·9·12월은 적용된 분기상한 표만 위에서부터 표시하고 월상한시간·월인정시간을 이어서 표시합니다. 두 분기상한 모두 아니오이면 월별 두 행만 표시합니다.',0),
  @('입력 오류는 즉시 오류창으로 안내합니다. 전체 붙여넣기 오류 복원과 재생성에는 매크로가 필요합니다. 정렬은 월별 A:K 전체 및 급량 표 전체를 대상으로 합니다.',0)
 )
 for($i=0;$i -lt $notes.Count;$i++){
  $r=14+$i;$z=$cfg.Range('E'+$r+':K'+$r);$z.Merge();SetV $cfg ('E'+$r) $notes[$i][0];$z.WrapText=$true;$z.HorizontalAlignment=-4131
  if($notes[$i][1] -eq 1){$z.Interior.Color=(RGB 235 240 245);$z.Font.Bold=$true;$z.Font.Color=(RGB 35 48 61);$z.RowHeight=23}else{$z.RowHeight=36}
 }
 # Normalize read area row heights without disturbing the form control's original row 1 height.
 $cfg.Range('2:12').RowHeight=22;$cfg.Range('13:13').RowHeight=18
 Write-Host ('READONLY='+$wb.ReadOnly+' PATH='+$wb.FullName);$wb.SaveCopyAs((Join-Path (Split-Path $dst) 'checkpoint-settings.xlsm'));Write-Host 'CHECKPOINT_SETTINGS_SAVED'
 # Keep exact primary displayed rows, no extra helper columns or sheets.
 $guardH='OR(설정!$B$12<>"정상",설정!$B$14<>"정상")'
 $guardM='OR(설정!$B$12<>"정상",설정!$B$13<>"정상")'
 $switchH='설정!$B$11="예"';$switchM='설정!$B$10="예"'
 $lines=[Collections.Generic.List[string]]::new();$lines.Add('Public Sub V33RestoreMonth(ByVal sh As Worksheet, ByVal m As Long, ByVal lastRow As Long)');$lines.Add('    Select Case m');for($mm=1;$mm -le 12;$mm++){$lines.Add('        Case '+$mm+': V33RestoreCompact'+$mm+' sh, lastRow')};$lines.Add('    End Select');$lines.Add('End Sub')
 foreach($sh in $wb.Worksheets){
  $sh.Activate();$xl.ActiveWindow.DisplayGridlines=$true;$sh.Range('A1').Borders.Item(5).LineStyle=-4142;$sh.Range('A1').Borders.Item(6).LineStyle=-4142
 }
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월');$last=LastRow $m;$sum=$last+1
  # Clear column-level leftover borders, then restore thin separators only within the data table.
  $sh.Range('J:K').Borders.LineStyle=-4142
  foreach($col in 'J','K'){
   $z=$sh.Range($col+'1:'+$col+$last);foreach($bi in 8,9,12){$border=$z.Borders.Item($bi);$border.LineStyle=1;$border.Weight=2;$border.Color=(RGB 215 220 227)}
  }
  $sh.Range('E'+$sum+':E'+($sum+3)).HorizontalAlignment=-4108
  if($m%3 -eq 0){
   $m1=$m-2;$m2=$m-1;$s1=(LastRow $m1)+1;$s2=(LastRow $m2)+1
   $p1=Ref $m1 '$M$2';$p2=Ref $m2 '$M$2'
   $q1=Ref $m1 ('$H$'+$s1);$q2=Ref $m2 ('$H$'+$s2);$q3='$H$'+$sum
   $hlimit=Inner ([string]$sh.Range('M17').Formula2)
   $haccepted=Guarded $guardH ('MIN(MAX(0,$F$'+$sum+'),'+$hlimit+')')
   $htotal='SUM('+ $p1+','+$p2+','+$haccepted+')'
   $mtotal='SUM('+ $q1+','+$q2+','+$q3+')'
   $hRawParts=@();$mRawParts=@()
   foreach($mm in $m1,$m2,$m){
    $sl=(LastRow $mm)+1;$lr=LastRow $mm
    $hRawParts+=('MIN(MAX(0,'+(Ref $mm ('$F$'+$sl))+'),MAX(0,VALUE(설정!$B$3))/24)')
    $mRawParts+=('MIN(SUM('+(Ref $mm ('$G$2:$H$'+$lr))+'),MAX(0,VALUE(설정!$B$7)))')
   }
   $hourLabels=@('분기상한',($m1.ToString()+'월'),($m2.ToString()+'월'),($m.ToString()+'월'),'분기초근합계','분기미달','분기초과','초근분기상한적용')
   $mealLabels=@('분기급량상한',($m1.ToString()+'월'),($m2.ToString()+'월'),($m.ToString()+'월'),'분기급량합계','분기급량미달','분기급량초과','급량분기상한적용')
   $hours=@('MAX(0,VALUE(설정!$B$8))',$p1,$p2,$haccepted,$htotal,('MAX(0,설정!$B$8/24-'+$htotal+')'),('MAX(0,SUM('+($hRawParts -join ',')+')-설정!$B$8/24)'),'설정!$B$11')|ForEach-Object{Guarded $guardH $_}
   $meals=@('MAX(0,VALUE(설정!$B$9))',$q1,$q2,$q3,$mtotal,('MAX(0,설정!$B$9-'+$mtotal+')'),('MAX(0,SUM('+($mRawParts -join ',')+')-설정!$B$9)'),'설정!$B$10')|ForEach-Object{Guarded $guardM $_}
   $monthLabels=@('월상한시간','월인정시간');$monthValues=@($hlimit,$haccepted)
   # Four complete layouts, formula-only; no names/hidden helpers or dependency on the physical row of a quarter calculation.
   $blocks=@(
    @{l=$monthLabels;v=$monthValues},
    @{l=($hourLabels+$monthLabels);v=($hours+$monthValues)},
    @{l=($mealLabels+$monthLabels);v=($meals+$monthValues)},
    @{l=($hourLabels+$mealLabels+$monthLabels);v=($hours+$meals+$monthValues)}
   )
   $z=$sh.Range('L1:M18');$z.FormatConditions.Delete();$z.ClearFormats();$z.Interior.Pattern=-4142;$z.Borders.LineStyle=-4142
   $z.Font.Name='맑은 고딕';$z.Font.Size=10;$z.Font.Color=(RGB 35 48 61);$z.VerticalAlignment=-4108;$z.HorizontalAlignment=-4108
   for($i=0;$i -lt 18;$i++){
    $r=$i+1
    foreach($which in 'l','v'){
     $parts=@()
     foreach($block in $blocks){
      $list=$block[$which]
      $parts+=if($i -ge $list.Count){'""'}elseif($which -eq 'l'){VbaString $list[$i]}else{$list[$i]}
     }
     $formula='=IF('+$switchH+',IF('+$switchM+','+$parts[3]+','+$parts[1]+'),IF('+$switchM+','+$parts[2]+','+$parts[0]+'))'
     $col=if($which -eq 'l'){'L'}else{'M'}
     $sh.Range($col+$r).Formula2=$formula
    }
   }
   # Correct time/count formats and dynamic shading following the active rows.
   $fc=$z.FormatConditions.Add(2,[Type]::Missing,'=$L1<>""');$fc.Interior.Color=(RGB 237 241 246);$fc.StopIfTrue=$false
   $fc=$z.FormatConditions.Add(2,[Type]::Missing,'=OR($L1="분기초근합계",$L1="분기급량합계",$L1="월인정시간")');$fc.Interior.Color=(RGB 216 233 245);$fc.Font.Bold=$true;$fc.SetFirstPriority();$fc.StopIfTrue=$false
   $fc=$sh.Range('M1:M18').FormatConditions.Add(2,[Type]::Missing,'=OR($L1="월상한시간",$L1="월인정시간",AND(ROW()>=2,ROW()<=7,INDIRECT("설정!B11")="예"))')
   $fc.NumberFormat='[h]:mm';$fc.StopIfTrue=$false;$fc.SetFirstPriority()
   foreach($r in ($sum+1),($sum+2)){
    $cell=$sh.Range('F'+$r);$f=[string]$cell.Formula2
    $cell.Formula2=$f.Replace('$M$17','INDEX($M$1:$M$18,1+8*(설정!$B$10="예")+8*(설정!$B$11="예"))')
   }
  }
  # Preserve all existing reset-repair formulas, with updated compact display and dynamic monthly reference.
  $lines.Add('Private Sub V33RestoreCompact'+$m+'(ByVal sh As Worksheet, ByVal lastRow As Long)')
  foreach($col in 'E','F','G','H'){$f=[string]$sh.Range($col+'2').Formula2R1C1;$lines.Add('        sh.Range("'+$col+'2:'+$col+'" & lastRow).Formula2R1C1 = '+(VbaString $f))}
  foreach($col in 'F','H'){for($r=$sum;$r -le $sum+3;$r++){$x=$sh.Range($col+$r);if($x.HasFormula){$lines.Add('        sh.Range("'+$col+$r+'").Formula2 = '+(VbaString ([string]$x.Formula2)))}}}
  for($r=1;$r -le $(if($m%3 -eq 0){18}else{2});$r++){foreach($col in 'L','M'){$x=$sh.Range($col+$r);if($x.HasFormula){$lines.Add('        sh.Range("'+$col+$r+'").Formula2 = '+(VbaString ([string]$x.Formula2)))}}}
  $lines.Add('End Sub')
  Write-Host ('MONTH_COMPLETE='+$m)
  if($m -eq 3){$wb.SaveCopyAs((Join-Path (Split-Path $dst) 'checkpoint-quarter.xlsm'));Write-Host 'CHECKPOINT_QUARTER_SAVED'}
 }
 $wb.SaveCopyAs((Join-Path (Split-Path $dst) 'checkpoint-all-layout.xlsm'));Write-Host 'CHECKPOINT_LAYOUT_SAVED'
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $st=$mod.ProcStartLine('V33RestoreMonth',0);$ct=$mod.ProcCountLines('V33RestoreMonth',0);$mod.DeleteLines($st,$ct)
 $canon=[Collections.Generic.List[string]]::new()
 foreach($line in $lines){
  if($line.Length -le 950){$canon.Add($line);continue}
  $q=$line.IndexOf(' = "');if($q -lt 0){throw 'cannot split line'}
  $prefix=$line.Substring(0,$q+3);$literal=$line.Substring($q+4,$line.Length-$q-5).Replace('""','"')
  $parts=[Collections.Generic.List[string]]::new()
  for($i=0;$i -lt $literal.Length;$i+=300){$parts.Add((VbaString $literal.Substring($i,[Math]::Min(300,$literal.Length-$i))))}
  if($parts.Count -gt 24){throw 'VBA continuation limit'}
  $canon.Add($prefix+($parts -join " & _`r`n            "))
 }
 $batch=[Collections.Generic.List[string]]::new();foreach($line in $canon){$batch.Add($line);if($line -eq 'End Sub'){$mod.InsertLines($mod.CountOfLines+1,($batch -join "`r`n"));$batch.Clear()}}
 Write-Host ('VBA_LINES='+$mod.CountOfLines)
 $wb.SaveCopyAs((Join-Path (Split-Path $dst) 'checkpoint-vba.xlsm'));Write-Host 'CHECKPOINT_VBA_SAVED'
 # Integer B8 validation in the event guard as well as native validation and formula check.
 $mod=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $st=$mod.ProcStartLine('V33CheckSettings',0);$ct=$mod.ProcCountLines('V33CheckSettings',0);$changed=$false
 for($r=$st;$r -lt $st+$ct;$r++){
  $line=$mod.Lines($r,1)
  if($line.Contains('V33NumberRange(b, 0, 2208, False)')){$mod.ReplaceLine($r,$line.Replace('V33NumberRange(b, 0, 2208, False)','V33NumberRange(b, 0, 2208, True)').Replace('0~2208 시간 수치','0~2208 정수 시간'));$changed=$true}
 }
 if(-not $changed){throw 'missing settings procedure guard'}
 $cfg.Activate();$cfg.Range('B1').Select();$xl.Calculation=-4105;$xl.CalculateFullRebuild();$savePath=Join-Path (Split-Path $dst) 'candidate-reopen.xlsm';$wb.SaveCopyAs($savePath);Write-Host 'CHECKPOINT_FINAL_COPY_SAVED';$wb.Close($false);$wb=$null;Copy-Item -LiteralPath $savePath -Destination $dst -Force
 # Execute real macro after reopening, verifying canonical repair does not undo new layout.
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true;$wb=$xl.Workbooks.Open($dst)
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null
 $xl.CalculateFullRebuild();$wb.ForceFullCalculation=$true;$finalPath=Join-Path (Split-Path $dst) 'candidate-reset.xlsm';$wb.SaveCopyAs($finalPath);$wb.Close($false);$wb=$null;Copy-Item -LiteralPath $finalPath -Destination $dst -Force
 Write-Host "CANDIDATE_SHA256=$((Get-FileHash -LiteralPath $dst).Hash)"
}catch{Write-Host ("BUILD_FAILURE="+$_.Exception.Message);Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
