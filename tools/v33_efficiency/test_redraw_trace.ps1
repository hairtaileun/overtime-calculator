param([string]$Original,[string]$Workbook,[string]$Root)
$ErrorActionPreference='Stop'
foreach($p in @($Original,$Workbook)){
 $copy=Join-Path $Root ('redrawtrace-'+[guid]::NewGuid()+'.xlsm');Copy-Item -LiteralPath $p -Destination $copy
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3
 $wb=$null
 try{
  $wb=$xl.Workbooks.Open($copy,0,$false)
  $xl.EnableEvents=$false
  $counter=$wb.VBProject.VBComponents.Add(1);$counter.Name='V33ProbeCounter'
  $counter.CodeModule.AddFromString(@'
Option Explicit
Public ProbeMonth As Long, ProbeLedger As Long, ProbeCfg As Long, ProbeCompact As Long, ProbeScreen As Long
Public Sub ProbeClear()
    ProbeMonth = 0: ProbeLedger = 0: ProbeCfg = 0: ProbeCompact = 0: ProbeScreen = 0
End Sub
Public Function ProbeGet() As String
    ProbeGet = ProbeMonth & "," & ProbeLedger & "," & ProbeCfg & "," & ProbeCompact & "," & ProbeScreen
End Function
'@)
  foreach($name in @($wb.CodeName,'V33Hardening','V33CompactLayout')){
   $mod=$wb.VBProject.VBComponents.Item($name).CodeModule
   $code=$mod.Lines(1,$mod.CountOfLines)
   $code=[regex]::Replace($code,'(?im)^(\s*Public Sub V33MonthPresentation[^\r\n]*)(\r?\n)','$1$2    ProbeMonth = ProbeMonth + 1'+[Environment]::NewLine)
   $code=[regex]::Replace($code,'(?im)^(\s*Public Sub V33LedgerPresentation[^\r\n]*)(\r?\n)','$1$2    ProbeLedger = ProbeLedger + 1'+[Environment]::NewLine)
   $code=[regex]::Replace($code,'(?im)^(\s*Public Sub V33SettingsPresentation[^\r\n]*)(\r?\n)','$1$2    ProbeCfg = ProbeCfg + 1'+[Environment]::NewLine)
   $code=[regex]::Replace($code,'(?im)^(\s*Public Sub V33FormatCompactSummaries[^\r\n]*)(\r?\n)','$1$2    ProbeCompact = ProbeCompact + 1'+[Environment]::NewLine)
   $code=[regex]::Replace($code,'(?im)^([ \t]*)Application\.ScreenUpdating = False','$1ProbeScreen = ProbeScreen + 1'+[Environment]::NewLine+'$1Application.ScreenUpdating = False')
   $mod.DeleteLines(1,$mod.CountOfLines);$mod.AddFromString($code)
  }
  $wb.Save();$wb.Close($false)
  $xl.EnableEvents=$true;$xl.AutomationSecurity=1
  $wb=$xl.Workbooks.Open($copy,0,$false)
  $xl.Run("'$($wb.Name)'!ProbeClear")
  $m=$wb.Worksheets.Item('1월');$cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량')
  for($i=0;$i -lt 20;$i++){
   $m.Range('C2').Value2=if($i%2){6/24}else{7/24}
   $m.Range('I2').Value2="note-$i"
   $cfg.Range('B3').Value2=if($i%2){66.0}else{67.0}
   $led.Range('B2').Value2=[double]($i+1000)
  }
  $counts=$xl.Run("'$($wb.Name)'!ProbeGet");Write-Host "NATIVE_REDRAW_TRACE $([IO.Path]::GetFileName($p)) month,ledger,config,compact,screenoff=$counts (80 valid direct changes)"
  if($p -eq $Workbook -and $counts -ne '0,0,0,0,0'){throw "normal input still triggers presentation or redraw suppression $counts"}
 }finally{if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl);Remove-Item -LiteralPath $copy -Force}
}
