param([string]$Marker,[int]$ExcelPid)
$ErrorActionPreference='Stop'
Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class DutyDialog {
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern IntPtr FindWindow(string cls,string title);
 [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd,out uint pid);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr hwnd,EnumProc cb,IntPtr arg);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr hwnd,StringBuilder text,int max);
 [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hwnd);
 [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr hwnd,int id);
 [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hwnd,uint msg,IntPtr wp,IntPtr lp);
 delegate bool EnumProc(IntPtr hwnd,IntPtr arg);
 public static string Text(IntPtr hwnd){var result=new StringBuilder();EnumChildWindows(hwnd,(child,arg)=>{var buf=new StringBuilder(2048);GetWindowText(child,buf,buf.Capacity);result.AppendLine(buf.ToString());return true;},IntPtr.Zero);return result.ToString();}
 public static uint Pid(IntPtr hwnd){uint p;GetWindowThreadProcessId(hwnd,out p);return p;}
}
'@
$deadline=[DateTime]::UtcNow.AddSeconds(25)
while([DateTime]::UtcNow -lt $deadline){
 $h=[DutyDialog]::FindWindow('#32770','휴일근무시간 확인')
 if($h -ne [IntPtr]::Zero -and [DutyDialog]::IsWindowVisible($h) -and [DutyDialog]::Pid($h) -eq $ExcelPid){
  $t=[DutyDialog]::Text($h)
  [IO.File]::WriteAllText($Marker,$t,[Text.UTF8Encoding]::new($false))
  Start-Sleep -Milliseconds 700
  $btn=[DutyDialog]::GetDlgItem($h,1)
  if($btn -ne [IntPtr]::Zero){$null=[DutyDialog]::PostMessage($btn,0xF5,[IntPtr]0,[IntPtr]0)}
  else{$null=[DutyDialog]::PostMessage($h,0x111,[IntPtr]1,[IntPtr]0)}
  Start-Sleep -Milliseconds 300
  if([DutyDialog]::IsWindowVisible($h)){$null=[DutyDialog]::PostMessage($h,0x111,[IntPtr]1,[IntPtr]0)}
  exit 0
 }
 Start-Sleep -Milliseconds 100
}
exit 1
