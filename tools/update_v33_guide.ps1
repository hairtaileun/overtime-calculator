#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
$dst=[IO.Path]::GetFullPath($Output)
if((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ine '3eb89a1bcf9d6a04379752cff2fac4ea6e3dfffcefc0f3a799dcc20fe0b11e10'){throw 'unexpected source digest'}
if(Test-Path -LiteralPath $dst){throw 'output exists'}
[IO.Directory]::CreateDirectory((Split-Path -Parent $dst))|Out-Null
Copy-Item -LiteralPath $src -Destination $dst
$notes=[ordered]@{
 E1='설정값은 B1:B10에서만 수정합니다. 오른쪽 예시는 참고용이며 자동 적용되지 않습니다.'
 E3='사용설명서 (v3.3)'
 E4='Excel 데스크톱에서 매크로를 허용해야 재생성과 근무 구분 변경 시 제외시간 자동 복원이 작동합니다.'
 E5='1. 최초 사용 및 다음 연도 파일 생성'
 E6='B1에 기준년도를 입력하고 재생성 버튼을 누릅니다. 토·일요일은 자동으로 휴일 지정됩니다.'
 E7='각 월 B열에서 공휴일(대체공휴일·선거일·음력 휴일 등)을 수동으로 휴일로 변경합니다.'
 E8='B2 일일상한, B3 월상한, B4/B5 인정 시작·종료시간, B6 휴일초근 여부를 확인합니다.'
 E9='B7 월급량상한, B8 비현업 분기 초근 상한, B9 분기급량상한, B10 현업/비현업을 확인합니다.'
 E10='중요: 월 급량 25개 기준 시행 전에는 B7의 25를 20으로 수정합니다. B9 기본값은 60개입니다.'
 E18='2. 각 월 C열 출근·D열 퇴근을 hh:mm으로 입력합니다. 같은 날짜 기준이며 자정 경과 자동 분할은 지원하지 않습니다.'
 E19='E열 제외시간은 평일 1:00, 휴일 0:00입니다. 필요시 날짜별 수정 가능하며 근무 구분이 바뀌면 기본 수식으로 복원됩니다.'
 E20='F열 일일초과: 인정시간 범위 내 평일은 9시간과 제외시간, 휴일초근 예는 제외시간을 차감하며 B2 상한을 적용합니다.'
 E22='B6 휴일초근이 아니오이면 휴일 초근은 0이며 출근시간을 입력한 휴일은 휴근 건수로 집계합니다.'
 E23='B2가 4시간일 때만 출근 08:00 이상 09:00 미만→09:00, 퇴근 18:00 초과 19:01 미만→18:00 보정이 적용됩니다.'
 E24='현업은 월상한(B3), 비현업은 월상한과 분기잔여시간(B8)을 함께 적용합니다. 분기 합계는 월인정시간만 집계합니다.'
 E26='3. 급량: 평일 출근 07:59:59 이하 및 퇴근 19:01 이상 각 1개, 휴일초근 예이면 인정시간 1:01 이상 1개입니다.'
 E27='급량은 현업·비현업 모두 월상한(B7)과 분기잔여(B9)를 동시에 적용합니다. 월상한 초과분은 분기에 합산하지 않습니다.'
 E28='예: 월 발생 30·28·32개, 월상한 25·분기 60이면 25·25·10개 인정. 월상한 20이면 20·20·20개 인정.'
 E29='4. 월별 원시초근·인정시간 및 급량 인정·미달·초과를 확인합니다. 분기말은 3·6·9·12월입니다.'
 E30='급량 시트에서 사용처·이월금·신청금액을 입력하고 월별 J/K열에 사용처·금액을 기록합니다. 급량 O/P열에서 사용·잔여를 확인합니다.'
 E31='평년 2월 29일은 빈 날짜이므로 입력하지 않습니다. 매크로 차단 시 출처와 README의 SHA-256을 확인한 후 파일 차단을 해제합니다.'
}
$xl=$null;$wb=$null;$success=$false
function Snapshot($book){
 $d=@{}
 foreach($sh in $book.Worksheets){
  $cells=$null
  try{$cells=$sh.UsedRange.SpecialCells(-4123)}catch{}
  if($cells){foreach($c in $cells.Cells){$d[$sh.Name+'!'+$c.Address()]=[string]$c.Formula}}
 }
 foreach($c in $book.VBProject.VBComponents){$cm=$c.CodeModule;$d['VBA:'+ $c.Name]=if($cm.CountOfLines){[string]$cm.Lines(1,$cm.CountOfLines)}else{''}}
 return $d
}
try{
 $xl=New-Object -ComObject Excel.Application
 $xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false
 $wb=$xl.Workbooks.Open($dst)
 $before=Snapshot $wb
 $cfg=$wb.Worksheets.Item('설정')
 $values=@();foreach($r in 1..10){$values+=([string]$cfg.Range('B'+$r).Value2)}
 foreach($a in $notes.Keys){
  $c=$cfg.Range($a)
  if(-not $c.MergeCells -or $c.MergeArea.Address() -ne ('$E$'+$c.Row+':$K$'+$c.Row)){throw "unexpected note merge $a"}
  $c.Value2=[string]$notes[$a];$c.MergeArea.WrapText=$true
  $c.MergeArea.RowHeight=if($notes[$a].Length -gt 85){60}elseif($notes[$a].Length -gt 55){45}else{30}
 }
 $xl.CalculateFullRebuild();$wb.Save();$wb.Close($false);$wb=$null
 $wb=$xl.Workbooks.Open($dst,0,$true);$cfg=$wb.Worksheets.Item('설정')
 $after=Snapshot $wb
 if($before.Count -ne $after.Count){throw 'formula/VBA count changed'}
 foreach($k in $before.Keys){if(-not $after.ContainsKey($k) -or $before[$k] -cne $after[$k]){throw "formula/VBA changed $k"}}
 foreach($r in 1..10){if([string]$cfg.Range('B'+$r).Value2 -cne $values[$r-1]){throw "setting changed B$r"}}
 foreach($a in $notes.Keys){if([string]$cfg.Range($a).Value2 -cne $notes[$a]){throw "guide mismatch $a"}}
 $wb.Close($false);$wb=$null;$success=$true
 Write-Host 'GUIDE_NATIVE_REOPEN_FORMULAS_VBA_SETTINGS_PASS'
}finally{
 if($wb){try{$wb.Close($false)}catch{}}
 if($xl){try{$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
 if(-not $success -and (Test-Path -LiteralPath $dst)){Remove-Item -LiteralPath $dst -Force}
}
