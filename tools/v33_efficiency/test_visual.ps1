param([string]$Original,[string]$Workbook,[string]$Root)
$ErrorActionPreference='Stop'
# Capture only a small, unchanging region of this test workbook while its own
# Excel window is the foreground window. No screen images are saved or uploaded.
Add-Type -TypeDefinition @'
using System;
using System.Threading;
using System.Diagnostics;
using System.Runtime.InteropServices;
public static class ExcelFrameProbe {
 [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
 [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
 [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h,out uint pid);
 [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
 [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a,uint b,bool attach);
 [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
 [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h,int cmd);
 public static bool FocusOwnWindow(IntPtr h){
  uint pid, oldId=GetWindowThreadProcessId(GetForegroundWindow(),out pid),current=GetCurrentThreadId();
  bool attached=oldId!=0 && oldId!=current && AttachThreadInput(current,oldId,true);
  try{ShowWindow(h,3);BringWindowToTop(h);return SetForegroundWindow(h);}finally{if(attached)AttachThreadInput(current,oldId,false);}
 }
 public static uint Pid(IntPtr h){uint p;GetWindowThreadProcessId(h,out p);return p;}

 [DllImport("user32.dll")] static extern IntPtr GetDC(IntPtr h);
 [DllImport("user32.dll")] static extern int ReleaseDC(IntPtr h,IntPtr dc);
 [DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr dc);
 [DllImport("gdi32.dll")] static extern bool DeleteDC(IntPtr dc);
 [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc,IntPtr obj);
 [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr obj);
 [DllImport("gdi32.dll")] static extern bool BitBlt(IntPtr d,int x,int y,int w,int h,IntPtr s,int sx,int sy,uint rop);
 [StructLayout(LayoutKind.Sequential)] struct BI {public uint size;public int width,height;public ushort planes,bpp;public uint compression,imageSize;public int x,y;public uint used,important;}
 [DllImport("gdi32.dll")] static extern IntPtr CreateDIBSection(IntPtr dc,ref BI bi,uint usage,out IntPtr bits,IntPtr section,uint offset);
 public static volatile bool Running; public static volatile int Samples, Changed, Invalid, IdleChanged, Unique, Miss, Uniform, BltFail;
 static Thread thread; static ulong first; static int w,h,x,y;static IntPtr hwnd;
 public static void Start(IntPtr win,int px,int py,int width,int height) {
  hwnd=win;x=px;y=py;w=width;h=height;Samples=Changed=Invalid=IdleChanged=Unique=Miss=Uniform=BltFail=0;first=0;Running=true;
  thread=new Thread(Sample);thread.IsBackground=true;thread.Start();
 }
 static void Sample() {
  IntPtr screen=GetDC(IntPtr.Zero),mem=CreateCompatibleDC(screen),bits;
  BI bi=new BI{size=(uint)Marshal.SizeOf(typeof(BI)),width=w,height=-h,planes=1,bpp=32};
  IntPtr bmp=CreateDIBSection(screen,ref bi,0,out bits,IntPtr.Zero,0), old=SelectObject(mem,bmp);
  int[] pix=new int[w*h];var timer=Stopwatch.StartNew();var hashes=new System.Collections.Generic.HashSet<ulong>();
  try{while(Running){
   if(GetForegroundWindow()!=hwnd){Invalid++;Miss++;Thread.Sleep(4);continue;}
   if(!BitBlt(mem,0,0,w,h,screen,x,y,0x00CC0020)){Invalid++;BltFail++;Thread.Sleep(4);continue;}
   Marshal.Copy(bits,pix,0,pix.Length);ulong hash=14695981039346656037UL;int dif=0,p0=pix[0]&0xFFFFFF;
   foreach(int p in pix){int rgb=p&0xFFFFFF;if(rgb!=p0)dif++;unchecked{hash^=(uint)rgb;hash*=1099511628211UL;}}
   if(dif<10){Uniform++;if(first!=0){if(timer.ElapsedMilliseconds<350)IdleChanged++;else Changed++;}Invalid++;Thread.Sleep(4);continue;}
   if(first==0)first=hash;
   if(timer.ElapsedMilliseconds<350){if(hash!=first)IdleChanged++;}
   else if(hash!=first)Changed++;
   hashes.Add(hash);Unique=hashes.Count;Samples++;
   Thread.Sleep(4);
  }}finally{SelectObject(mem,old);DeleteObject(bmp);DeleteDC(mem);ReleaseDC(IntPtr.Zero,screen);}
 }
 public static void Stop(){Running=false;if(thread!=null)thread.Join(3000);}
}
'@
foreach($p in @($Original,$Workbook)){
 $copy=Join-Path $Root ('visual-'+[guid]::NewGuid()+'.xlsm');Copy-Item -LiteralPath $p -Destination $copy
 $xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1
 $wb=$null
 try{
  $wb=$xl.Workbooks.Open($copy,0,$false);$sh=$wb.Worksheets.Item('1월')
  $xl.Visible=$true;$xl.WindowState=-4137;$sh.Activate();$sh.Range('C2').Select()
  $hwnd=[IntPtr]([long]$xl.Hwnd);for($j=0;$j -lt 8;$j++){[void][ExcelFrameProbe]::FocusOwnWindow($hwnd);Start-Sleep -Milliseconds 250;if([ExcelFrameProbe]::GetForegroundWindow() -eq $hwnd){break}};Start-Sleep -Milliseconds 300
  $fg=[ExcelFrameProbe]::GetForegroundWindow()
  Write-Host "FOCUS excel=$hwnd excelPid=$([ExcelFrameProbe]::Pid($hwnd)) foreground=$fg foregroundPid=$([ExcelFrameProbe]::Pid($fg))"
  if($fg -ne $hwnd){Write-Host "VISUAL_UNAVAILABLE $([IO.Path]::GetFileName($p)) foreground not test window";continue}
  $aw=$xl.ActiveWindow
  $x=$aw.PointsToScreenPixelsX([int]($sh.Range('A8').Left+2))
  $y=$aw.PointsToScreenPixelsY([int]($sh.Range('A8').Top+2))
  $w=$aw.PointsToScreenPixelsX([int]($sh.Range('B12').Left+$sh.Range('B12').Width-2))-$x
  $h=$aw.PointsToScreenPixelsY([int]($sh.Range('A12').Top+$sh.Range('A12').Height-2))-$y
  if($w -lt 30 -or $h -lt 30 -or $w -gt 1000 -or $h -gt 1000){Write-Host 'VISUAL_UNAVAILABLE invalid region';continue}
  [ExcelFrameProbe]::Start($hwnd,$x,$y,$w,$h)
  Start-Sleep -Milliseconds 400
  for($i=0;$i -lt 100;$i++){$sh.Range('C2').Value2=if($i%2){6/24}else{7/24};Start-Sleep -Milliseconds 10}
  Start-Sleep -Milliseconds 300
  [ExcelFrameProbe]::Stop()
  Write-Host "VISUAL $([IO.Path]::GetFileName($p)) samples=$([ExcelFrameProbe]::Samples) changed=$([ExcelFrameProbe]::Changed) idleChanged=$([ExcelFrameProbe]::IdleChanged) invalid=$([ExcelFrameProbe]::Invalid) foregroundMiss=$([ExcelFrameProbe]::Miss) uniform=$([ExcelFrameProbe]::Uniform) bltFail=$([ExcelFrameProbe]::BltFail) unique=$([ExcelFrameProbe]::Unique) region=${w}x${h}"
 }finally{[ExcelFrameProbe]::Stop();if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl);Remove-Item -LiteralPath $copy -Force}
}
