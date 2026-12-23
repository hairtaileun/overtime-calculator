param([string]$Workbook,[string]$ExpectedSha256)
$ErrorActionPreference='Stop'
if((Get-FileHash $Workbook).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.Visible=$false;$xl.AutomationSecurity=1
$wb=$null;$checks=0
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$true)
 $before=@{}
 foreach($sh in $wb.Worksheets){
   $cells=$sh.UsedRange.SpecialCells(-4123)
   foreach($c in $cells.Cells){$key="$($sh.Name)!$($c.Address())";$before[$key]=[string]$c.Formula2}
 }
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null;$xl.CalculateFullRebuild()
 foreach($sh in $wb.Worksheets){
   $cells=$sh.UsedRange.SpecialCells(-4123)
   foreach($c in $cells.Cells){
      $key="$($sh.Name)!$($c.Address())"
      if(-not $before.ContainsKey($key) -or $before[$key] -cne [string]$c.Formula2){throw "Reset formula changed $key BEFORE=$($before[$key]) AFTER=$($c.Formula2)"}
      $checks++
   }
 }
 if($checks -ne $before.Count){throw "formula count changed $checks/$($before.Count)"}
 Write-Host "V33_EXACT_RESET_PASS=$checks"
}finally{if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
