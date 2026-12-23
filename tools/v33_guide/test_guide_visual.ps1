param([string]$Original,[string]$Workbook,[string]$Manifest,[string]$Root)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
$doc=Get-Content -Raw -Encoding UTF8 -LiteralPath $Manifest|ConvertFrom-Json
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class GuideWindow {
 [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
 [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h,out uint pid);
 [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
 [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a,uint b,bool attach);
 [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
 [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h,int cmd);
 public static void Focus(IntPtr h){uint p,old=GetWindowThreadProcessId(GetForegroundWindow(),out p),cur=GetCurrentThreadId();bool att=old!=0&&old!=cur&&AttachThreadInput(cur,old,true);try{ShowWindow(h,3);BringWindowToTop(h);SetForegroundWindow(h);}finally{if(att)AttachThreadInput(cur,old,false);}}
}
'@
function CaptureRange($xl,$wb,$s,[string]$range,[string]$name){
 $wb.Activate();$s.Activate();$xl.Visible=$true;$xl.WindowState=-4137;$xl.ActiveWindow.Zoom=100
 $s.Range($range).Cells.Item(1,1).Select();$xl.ActiveWindow.ScrollRow=$s.Range($range).Row;$xl.ActiveWindow.ScrollColumn=1
 $hwnd=[IntPtr]([long]$xl.Hwnd)
 for($i=0;$i -lt 5;$i++){[GuideWindow]::Focus($hwnd);Start-Sleep -Milliseconds 200;if([GuideWindow]::GetForegroundWindow() -eq $hwnd){break}}
 $img=$null
 for($i=0;$i -lt 4;$i++){
  try{[System.Windows.Forms.Clipboard]::Clear();$s.Range($range).CopyPicture(1,2);Start-Sleep -Milliseconds 400;$img=[System.Windows.Forms.Clipboard]::GetImage();if($img -and $img.Width -gt 100 -and $img.Height -gt 30){break}}catch{Write-Host "capture attempt $name $_"}
  if($img){$img.Dispose();$img=$null};Start-Sleep -Milliseconds 200
 }
 if(-not $img){throw "Excel CopyPicture failed $name"}
 try{
  $path=Join-Path $Root "$name.png";$img.Save($path,[System.Drawing.Imaging.ImageFormat]::Png)
  if([Math]::Abs(($img.Width/$img.Height)/($s.Range($range).Width/$s.Range($range).Height)-1) -gt 0.08){throw "render dimensions mismatch $name"}
  Write-Host "GUIDE_RENDER $name $range width=$($img.Width) height=$($img.Height) bytes=$((Get-Item -LiteralPath $path).Length)"
  $b=[Convert]::ToBase64String([IO.File]::ReadAllBytes($path));for($j=0;$j -lt $b.Length;$j+=3000){Write-Host "GUIDE_PNG $name $($b.Substring($j,[Math]::Min(3000,$b.Length-$j)))"}
 }finally{$img.Dispose();$xl.CutCopyMode=$false}
}
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1;$wb=$null;$probe=$null
try{
 $wb=$xl.Workbooks.Open($Original,0,$true);$s=$wb.Worksheets.Item('설정');CaptureRange $xl $wb $s 'A1:K13' 'before_top';CaptureRange $xl $wb $s 'E14:K31' 'before_manual';$wb.Close($false);$wb=$null
 $wb=$xl.Workbooks.Open($Workbook,0,$true);$s=$wb.Worksheets.Item('설정');if($wb.Worksheets.Count -ne 14){throw 'sheet count'}
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1);AssertGuideFit $s $scratch $doc;$probe.Close($false);$probe=$null
 foreach($prop in $doc.top.PSObject.Properties){if([string]$s.Range($prop.Name).Value2 -cne [string]$prop.Value){throw "top text mismatch $($prop.Name)"}}
 foreach($r in $doc.rows){$n=[int]$r.row;if($r.kind -eq 'pair'){if([string]$s.Range("E$n").Value2 -cne [string]$r.label -or [string]$s.Range("F$n").Value2 -cne [string]$r.text){throw "pair mismatch $n"}}elseif($r.kind -in 'tableHeader','table'){$idx=0;foreach($c in 'E','F','G','H','I','J','K'){$cell=$s.Range("$c$n");if([string]$cell.Text -cne [string]$r.values[$idx]){throw "example mismatch $c$n"};if($r.kind -eq 'table' -and $c -ne 'E'){if($cell.Value2 -is [string]){throw "numeric example stored as text $c$n"};if($cell.Errors.Item(3).Value){throw "number-as-text indicator $c$n"}};$idx++}}else{if([string]$s.Range("E$n").Value2 -cne [string]$r.text){throw "text mismatch $n"}}}
 if($s.Range('E13').Hyperlinks.Count -ne 1 -or $s.Range('E13').Hyperlinks.Item(1).Address -cne 'https://github.com/hairtaileun/overtime-calculator'){throw 'download link'}
 CaptureRange $xl $wb $s 'A1:K13' 'after_top'
 CaptureRange $xl $wb $s 'E14:K28' 'after_settings_input'
 CaptureRange $xl $wb $s 'E29:K43' 'after_examples_results'
 CaptureRange $xl $wb $s 'E44:K54' 'after_ledger_year'
 Write-Host 'GUIDE_RENDER_PASS four native Excel sections at 100% plus original top and manual'
}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
