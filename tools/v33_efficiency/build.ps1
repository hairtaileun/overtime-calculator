param([string]$Original,[string]$Workbook,[string]$Root)
$ErrorActionPreference='Stop'
Copy-Item -LiteralPath $Original -Destination $Workbook
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$false)
 $xl.EnableEvents=$false
 foreach($n in 'ThisWorkbook','Module1','V33CompactLayout','V33Hardening'){
  $name=if($n -eq 'ThisWorkbook'){$wb.CodeName}else{$n}
  $module=$wb.VBProject.VBComponents.Item($name).CodeModule
  $module.DeleteLines(1,$module.CountOfLines)
  $source=[IO.File]::ReadAllText((Join-Path $Root "$n.bas"),[Text.Encoding]::UTF8)
  $module.AddFromString($source)
  Write-Host "PATCH $name lines=$($module.CountOfLines)"
 }
 $wb.Save();$wb.Close($false)
 Write-Host "BUILT $((Get-FileHash $Workbook).Hash) size=$((Get-Item $Workbook).Length)"
}finally{$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
