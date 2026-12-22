#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop';$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src).Hash -ine 'fc7045ec323a4b0b3eb6dc5b3fd87f5152ddf44662fcc89abf5d98b548d779ba'){throw 'unexpected source digest'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'};Copy-Item -LiteralPath $src -Destination $dst
$xl=$null;$wb=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false
 $mod=$wb.VBProject.VBComponents.Item('V33CompactLayout').CodeModule
 $mod.DeleteLines(1,$mod.CountOfLines);$mod.AddFromString((Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_compact_reset.bas')))
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $start=$mod.ProcStartLine('V33RestoreMonth',0);$end=$start+$mod.ProcCountLines('V33RestoreMonth',0);$hook=0
 for($i=$start;$i -lt $end;$i++){if(([string]$mod.Lines($i,1)).Trim() -eq 'If m Mod 3 = 0 Then V33CompactRestore sh, m, lastRow'){$hook=$i;break}}
 if(-not $hook){throw 'restore hook missing'}
 $mod.InsertLines($hook,'    V33MonthDutySummary sh, lastRow')
 $cfg=$wb.Worksheets.Item('설정');$cfg.Range('E23').Value2='휴일근무수당: 예이면 휴일 초근·급량은 0이며 정상 출근 기록이 있는 휴일은 휴근으로 집계합니다(퇴근 미입력도 집계). 아니오이면 휴근 제목·건수를 표시하지 않고 휴일 초근을 계산합니다.'
 $cfg.Range('E23:K23').RowHeight=42
 $cfg.Range('E30').Value2='3·6·9·12월은 적용된 초근·급량 분기표와 월시간표를 위에서부터 표시하며 적용 여부 행은 생략합니다. 모든 월의 월시간표와 각 분기표는 중간 굵기 테두리로 구분하고 합계는 좋음, 미달·초과는 보통 스타일을 사용합니다.'
 $cfg.Range('E30:K30').RowHeight=42
 $wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true;$wb=$xl.Workbooks.Open($dst)
 # Pristine 2027 source, re-run canonical regeneration so all changed formulas are also tested at creation.
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null
 $xl.Run("'$($wb.Name)'!V33FormatCompactSummaries")|Out-Null
 $xl.CalculateFullRebuild();$wb.Worksheets.Item('설정').Activate();$wb.Save();$wb.Close($false);$wb=$null
 Write-Host "SUMMARY_SHA256=$((Get-FileHash -LiteralPath $dst).Hash.ToLowerInvariant())"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
