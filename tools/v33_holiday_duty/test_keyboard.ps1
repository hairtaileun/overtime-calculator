param([string]$Workbook,[string]$ExpectedSha256)
$ErrorActionPreference='Stop'
if((Get-FileHash $Workbook).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class ExcelFocus {
 [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
 [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h,out uint pid);
 [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
 [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a,uint b,bool attach);
 [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
 [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h,int cmd);
 public static uint Pid(IntPtr h){uint p;GetWindowThreadProcessId(h,out p);return p;}
 public static void Focus(IntPtr h){uint p,old=GetWindowThreadProcessId(GetForegroundWindow(),out p),cur=GetCurrentThreadId();bool att=old!=0&&old!=cur&&AttachThreadInput(cur,old,true);try{ShowWindow(h,3);BringWindowToTop(h);SetForegroundWindow(h);}finally{if(att)AttachThreadInput(cur,old,false);}}
}
'@
$checks=0
function Check($ok,$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Focus {
 $handle=[IntPtr]([long]$xl.Hwnd)
 [ExcelFocus]::Focus($handle);Start-Sleep -Milliseconds 100
 Check ([ExcelFocus]::GetForegroundWindow() -eq $handle) 'Excel foreground'
}
function Key($keys){Focus;[System.Windows.Forms.SendKeys]::SendWait($keys);Start-Sleep -Milliseconds 220}
function PasteRun($from,$dests,$tag){
 $from.Worksheet.Parent.Activate();$from.Worksheet.Activate();$from.Select();Key '^c'
 Check ($xl.CutCopyMode -eq 1) "$tag Ctrl+C"
 foreach($rg in $dests){
  $rg.Worksheet.Parent.Activate();$rg.Worksheet.Activate();$rg.Select();Key '^v'
  Check ($xl.CutCopyMode -eq 1) "$tag Ctrl+V retains clipboard"
  for($r=1;$r -le $from.Rows.Count;$r++){for($c=1;$c -le $from.Columns.Count;$c++){
   $v=$from.Cells.Item($r,$c).Value2;$got=$rg.Cells.Item($r,$c).Value2
   Check ([string]$got -ceq [string]$v) "$tag pasted value"
  }}
 }
 Key '{ESC}';$dests[-1].Offset(1,0).Select();$xl.Calculate()
 Check ($xl.ScreenUpdating -eq $true) "$tag screen updating enabled"
 Write-Host "KEYBOARD_PASS $tag"
}
$xl=New-Object -ComObject Excel.Application;$xl.Visible=$true;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1
$wb=$null;$ext=$null
try{
 Write-Host "Excel=$($xl.Version) interactive=$([Environment]::UserInteractive) session=$([Diagnostics.Process]::GetCurrentProcess().SessionId)"
 $wb=$xl.Workbooks.Open($Workbook,0,$true);$cfg=$wb.Worksheets.Item('설정');$ledger=$wb.Worksheets.Item('급량')
 $sh=$wb.Worksheets.Item('1월')
 # Real keyboard entry: separate child detects and dismisses the actual warning window.
 foreach($case in @(@('C2','09:01',(9/24)),@('D2','17:59',(18/24)))){
  $sh=$wb.Worksheets.Item('1월');$sh.Activate();$sh.Range('B2').Value2='휴일';$sh.Range('C2').Value2=8/24;$sh.Range('D2').Value2=18.5/24
  Start-Sleep -Milliseconds 500
  $sh.Activate();Focus
  [System.Windows.Forms.SendKeys]::SendWait('^g');Start-Sleep -Milliseconds 300
  [System.Windows.Forms.SendKeys]::SendWait($case[0]+'{ENTER}');Start-Sleep -Milliseconds 500
  $marker=Join-Path ([IO.Path]::GetTempPath()) ("v33-duty-"+[Guid]::NewGuid().ToString()+".txt")
  $pidExcel=[ExcelFocus]::Pid([IntPtr]([long]$xl.Hwnd))
  $child=Start-Process -FilePath (Get-Command pwsh).Source -ArgumentList @('-NoProfile','-File',('"' +(Join-Path $PSScriptRoot 'dismiss_warning.ps1')+'"'),'-Marker',('"'+$marker+'"'),'-ExcelPid',$pidExcel) -WindowStyle Hidden -PassThru
  $selected=[string]$xl.ActiveCell.Address($false,$false)
  Check ($selected -ceq $case[0]) "actual keyboard selection $selected expected $($case[0])"
  Write-Host "DUTY_INPUT_TARGET $selected"
  [System.Windows.Forms.SendKeys]::SendWait($case[1]);Start-Sleep -Milliseconds 250;[System.Windows.Forms.SendKeys]::SendWait('{ENTER}')
  Start-Sleep -Milliseconds 500
  if(-not $child.WaitForExit(30000)){throw 'warning dialog observer timeout'}
  Check ($child.ExitCode -eq 0 -and (Test-Path $marker)) 'visible warning appeared'
  $message=Get-Content -Raw -Encoding UTF8 $marker;Remove-Item $marker
  Write-Host ('DUTY_WARNING_TEXT '+($message -replace '[\r\n]+',' '));Check ($message -match [regex]::Escape($case[0])) 'warning identifies correct cell'
  Check ($message -match '09:00~18:00' -and $message -match '지급 대상이 아닙니다') 'warning text'
  $expected=[double]$case[2];$actual=$null
  for($i=0;$i -lt 20;$i++){Start-Sleep -Milliseconds 150;$actual=$sh.Range([string]$case[0]).Value2;if($null -ne $actual -and [Math]::Abs([double]$actual-$expected) -lt 1e-7){break}}
  Write-Host "DUTY_NEARBY C2=$($sh.Range('C2').Text) D2=$($sh.Range('D2').Text) C3=$($sh.Range('C3').Text) D3=$($sh.Range('D3').Text) C4=$($sh.Range('C4').Text) D4=$($sh.Range('D4').Text)"
  Write-Host "DUTY_KEYBOARD $($case[0]) expected=$expected actual=$actual text=$($sh.Range([string]$case[0]).Text)"
  Check ($null -ne $actual -and [Math]::Abs([double]$actual-$expected) -lt 1e-7) "keyboard corrected time $($case[0]) expected=$expected actual=$actual"
  Check ($sh.Range('F36').Value2 -eq 1) 'visible duty count'
  # A new real Excel window avoids the automation SendKeys focus state after modal dismissal.
  $wb.Close($false);$wb=$null;$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  $xl=New-Object -ComObject Excel.Application;$xl.Visible=$true;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1
  $wb=$xl.Workbooks.Open($Workbook,0,$true);$cfg=$wb.Worksheets.Item('설정');$ledger=$wb.Worksheets.Item('급량')
 }
 Write-Host 'DUTY_WARNING_VISIBLE_PASS' 
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $sh.Range('C2').Value2=8/24;$sh.Range('D2').Value2=18.5/24
  PasteRun $sh.Range('C2:D2') @($sh.Range('C3'),$sh.Range('C4'),$sh.Range('C5')) "month-$m-times"
  foreach($r in 3..5){Check ($sh.Range("C$r").NumberFormat -eq 'hh:mm' -and $sh.Range("D$r").Validation.ShowError) "month $m styles $r"}
 }
 PasteRun $cfg.Range('G2:G13') @($cfg.Range('B1'),$cfg.Range('B1'),$cfg.Range('B1')) 'general-preset'
 Check ($cfg.Range('B12').Value2 -eq '아니오' -and $cfg.Range('B13').Value2 -eq '정상') 'general live mode'
 PasteRun $cfg.Range('F2:F13') @($cfg.Range('B1'),$cfg.Range('B1'),$cfg.Range('B1')) 'field-preset'
 Check ($cfg.Range('B12').Value2 -eq '예') 'field live mode'
 $sh=$wb.Worksheets.Item('1월')
 $sh.Range('I2').Value2='memo'
 PasteRun $sh.Range('I2') @($sh.Range('I3'),$sh.Range('I4'),$sh.Range('I5')) 'memo'
 $sh.Range('J2').Value2=[string]$ledger.Range('A2').Value2;$sh.Range('K2').Value2=1000.0
 PasteRun $sh.Range('J2:K2') @($sh.Range('J3'),$sh.Range('J4'),$sh.Range('J5')) 'vendor-money'
 $ledger.Range('B2').Value2=7000.0
 PasteRun $ledger.Range('B2') @($ledger.Range('C2'),$ledger.Range('D2'),$ledger.Range('E2')) 'ledger'
 $ext=$xl.Workbooks.Add();$source=$ext.Worksheets.Item(1).Range('A1')
 $source.Value2=7/24;$source.NumberFormat='0.000';$source.Interior.Color=255;$source.Font.Bold=$true
 PasteRun $source @($sh.Range('C10'),$sh.Range('C11'),$sh.Range('C12')) 'external-format'
 foreach($r in 10..12){$c=$sh.Range("C$r");Check ($c.NumberFormat -eq 'hh:mm' -and -not $c.Font.Bold -and $c.Interior.Pattern -eq -4142 -and $c.Validation.ShowError) "external style restored $r"}
 Write-Host "KEYBOARD_NATIVE_PASS=$checks"
}finally{if($ext){$ext.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
