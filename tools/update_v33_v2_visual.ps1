#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src).Hash -ine 'd96978699c18c9f92ac84901dedc82d25657e3d1b0dd01aec213ea2ffac82c70'){throw 'unexpected source digest'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'}
Copy-Item -LiteralPath $src -Destination $dst
function RGB([int]$r,[int]$g,[int]$b){$r+256*$g+65536*$b}
function Grid($range){
 foreach($edge in 7,8,9,10,11,12){$b=$range.Borders.Item($edge);$b.LineStyle=1;$b.Weight=2;$b.Color=0}
 foreach($edge in 5,6){$range.Borders.Item($edge).LineStyle=-4142}
}
function UseStyle($cell,$style){
 $fmt=$cell.NumberFormat;$ha=$cell.HorizontalAlignment;$va=$cell.VerticalAlignment
 $cell.Style=$style.Name
 $cell.NumberFormat=$fmt;$cell.HorizontalAlignment=$ha;$cell.VerticalAlignment=$va
}
$xl=$null;$wb=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false
 $good=$null;$neutral=$null
 foreach($st in $wb.Styles){
  if($st.Name -in 'Good','좋음' -or $st.NameLocal -eq '좋음'){$good=$st}
  if($st.Name -in 'Neutral','보통' -or $st.NameLocal -eq '보통'){$neutral=$st}
 }
 if($null -eq $good -or $null -eq $neutral){throw 'built-in Good/Neutral styles missing'}
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item("$($m)월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32};$sum=$last+1
  $sh.Range("A2:B$last").FormatConditions.Delete()
  $sh.Range("A2:B$last").Interior.Color=16777215
  $sh.Range("A2:B$last").Font.Color=(RGB 33 47 61)
  $holiday=$sh.Range("A2:A$last").FormatConditions.Add(2,[Type]::Missing,'=AND($A2<>"",$B2="휴일")')
  $holiday.Interior.Color=(RGB 255 255 0);$holiday.Font.Color=(RGB 255 0 0);$holiday.StopIfTrue=$true
  $sh.Range("F2:H$last").Interior.Color=16777215
  $sh.Range("E$($sum):H$($sum+3)").Interior.Pattern=-4142
  $sh.Range("E$($sum):H$($sum+3)").Borders.LineStyle=-4142
  $sh.Range("E$sum").Value2='인정초근';$sh.Range("G$sum").Value2='인정급량'
  foreach($c in 'F','H'){
   UseStyle $sh.Range("${c}${sum}") $good
   UseStyle $sh.Range("${c}$($sum+1)") $neutral
   UseStyle $sh.Range("${c}$($sum+2)") $neutral
  }
  Grid $sh.Range("A1:H$last")
  Write-Host "MONTH_STYLE=$m"
 }
 # Keep actual Excel table and its filter; don't replace it with an ordinary range.
 if($wb.Worksheets.Item('급량').ListObjects.Item('V33Ledger').Range.Columns.Count -ne 17){throw 'ledger table changed'}
 $cfg=$wb.Worksheets.Item('설정')
 $link=$cfg.Range('E13:K13');$link.Merge()
 $cfg.Hyperlinks.Add($cfg.Range('E13'),'https://github.com/hairtaileun/overtime-calculator','', '최신 배포본 다운로드','최신 버전 다운로드: https://github.com/hairtaileun/overtime-calculator')|Out-Null
 $link.Font.Name='맑은 고딕';$link.Font.Size=10;$link.VerticalAlignment=-4108;$link.HorizontalAlignment=-4131;$link.RowHeight=23
 $cfg.Range('E21').Value2='E열 제외시간은 평일 01:00, 휴일 00:00이 기본입니다. 추가 공제가 있으면 서식을 지울 필요 없이 기존 수식 위에 총 제외시간(HH:MM)을 직접 입력하세요. 예: 평일 기본 1시간 + 추가 30분은 01:30. 서식을 지워도 유효한 시간값이면 계산되지만 테두리·표시형식 보존을 위해 직접 덮어쓰세요. 평일/휴일 구분을 바꾸거나 재생성하면 기본값으로 복원됩니다.'
 $cfg.Range('E21:K21').RowHeight=66
 $cfg.Range('E24').Value2='하단 인정초근은 일일 초과근무 인정시간의 합계(월·분기 상한 적용 전)입니다. 우측 월인정시간은 월·분기 상한 적용 후 실제 인정시간입니다. 상한미달 및 상한초과도 확인합니다.'
 $cfg.Range('E24:K24').RowHeight=42
 $cfg.Range('E28').Value2='급량 시트에 사용처와 이월금·월별 신청금액을 등록합니다. 첫 행 필터는 자동 확장되는 장부 표의 정렬·조회용입니다. 각 월 J열 사용처를 먼저 선택하고 K열에 사용금액을 입력하며, 잔여금은 급량 P열에서 확인합니다.'
 $cfg.Range('E28:K28').RowHeight=42
 $cfg.Range('E30').Value2='3·6·9·12월은 적용된 초근 분기표·급량 분기표·월상한시간/월인정시간을 각각 굵은 테두리로 구분합니다. 두 분기상한 모두 아니오이면 월별 두 행만 표시합니다.'
 $cfg.Range('E30:K30').RowHeight=36
 # Replace the isolated source module, keeping all calculation formulas intact.
 $mod=$wb.VBProject.VBComponents.Item('V33CompactLayout').CodeModule
 if($mod.ProcCountLines('V33StyleCompactSheet',0) -lt 10){throw 'unexpected compact module'}
 $mod.DeleteLines(1,$mod.CountOfLines)
 $mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_compact_reset.bas')))
 # Keep February's reserved leap-date row's border aligned with the generated calendar.
 # On both successful reset and rollback, refresh the actual month-end grid.
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $start=$mod.ProcStartLine('V33ApplyReset',0);$count=$mod.ProcCountLines('V33ApplyReset',0);$hooks=@()
 for($i=$start;$i -lt $start+$count;$i++){
  if(([string]$mod.Lines($i,1)).Trim().StartsWith('ThisWorkbook.V33CaptureDayTypes: ThisWorkbook.V33CaptureVendors: ThisWorkbook.V33CaptureMonths: ThisWorkbook.V33CaptureSettings')){$hooks+= $i}
 }
 if($hooks.Count -ne 2){throw "reset/rollback hooks $($hooks.Count)"}
 foreach($i in ($hooks|Sort-Object -Descending)){$mod.InsertLines($i,'    V33RefreshFebruaryGrid')}
 $wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true;$wb=$xl.Workbooks.Open($dst)
 $xl.Run("'$($wb.Name)'!V33FormatCompactSummaries")|Out-Null
 $xl.Run("'$($wb.Name)'!V33RefreshFebruaryGrid")|Out-Null
 $xl.CalculateFullRebuild();$wb.Worksheets.Item('설정').Activate();$wb.Save();$wb.Close($false);$wb=$null
 Write-Host "V2_VISUAL_SHA256=$((Get-FileHash -LiteralPath $dst).Hash.ToLowerInvariant())"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
