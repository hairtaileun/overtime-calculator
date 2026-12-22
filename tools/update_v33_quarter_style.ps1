#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
if((Get-FileHash -LiteralPath $src).Hash -ine 'a0eb33aa7ce9a1601120c37033256880c3c7359f5d14a66da768c0ee2df691cd'){throw 'unexpected source digest'}
$dst=[IO.Path]::GetFullPath($Output);if(Test-Path -LiteralPath $dst){throw 'Output exists'}
Copy-Item -LiteralPath $src -Destination $dst
$xl=$null;$wb=$null
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst);$xl.EnableEvents=$false
 $mod=$wb.VBProject.VBComponents.Item('V33CompactLayout').CodeModule
 $start=$mod.ProcStartLine('V33StyleCompactSheet',0)
 $count=$mod.ProcCountLines('V33StyleCompactSheet',0)
 $old=[string]$mod.Lines($start,$count)
 if($old -notmatch 'Private Sub V33StyleCompactSheet' -or $old -notmatch 'monthRow' -or $old -notmatch 'End Sub'){throw 'unexpected style procedure'}
 $new=(Get-Content -Raw -LiteralPath (Join-Path $PSScriptRoot 'v33_compact_reset.bas'))
 $match=[regex]::Match($new,'(?ms)^Private Sub V33StyleCompactSheet\(.*?^End Sub\s*$')
 if(-not $match.Success){throw 'style procedure not found'}
 $mod.DeleteLines($start,$count);$mod.InsertLines($start,$match.Value.TrimEnd())
 $ref=$wb.Worksheets.Item('1월')
 foreach($m in 3,6,9,12){
  $sh=$wb.Worksheets.Item("$($m)월")
  foreach($c in 'L','M'){$sh.Columns.Item($c).ColumnWidth=$ref.Columns.Item($c).ColumnWidth}
 }
 $wb.Save();$wb.Close($false);$wb=$null
 $xl.AutomationSecurity=1;$xl.EnableEvents=$true
 $wb=$xl.Workbooks.Open($dst);$xl.Run("'$($wb.Name)'!V33FormatCompactSummaries")|Out-Null
 $xl.CalculateFullRebuild();$wb.Worksheets.Item('설정').Activate();$wb.Save();$wb.Close($false);$wb=$null
 Write-Host "QUARTER_STYLE_SHA256=$((Get-FileHash -LiteralPath $dst).Hash.ToLowerInvariant())"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
