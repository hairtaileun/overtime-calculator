#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
$path=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'digest mismatch'}
$xl=$null;$wb=$null;$probe=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($path,0,$true)
 $cfg=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량');$m3=$wb.Worksheets.Item('3월')

 # 1. UX #1: Paste G2:G13 -> B1, keep CutCopyMode active, immediately activate 3월 -> quarter summary formats already fixed!
 $cfg.Activate()
 $cfg.Range('G2:G13').Copy()|Out-Null
 $cfg.Range('B1').PasteSpecial(-4104)|Out-Null
 Check ($xl.CutCopyMode -eq 1) 'CutCopyMode retained on settings after paste'
 $m3.Activate()
 Check ($m3.Range('M1').Text -eq '177') "3월 M1 immediately formatted (actual=$($m3.Range('M1').Text))"
 Check ($m3.Range('M5').Text -eq '30:00') "3월 M5 immediately formatted (actual=$($m3.Range('M5').Text))"
 Check ($m3.Range('M6').Text -eq '147:00') "3월 M6 immediately formatted (actual=$($m3.Range('M6').Text))"
 Check ($m3.Range('M8').Text -eq '67:00') "3월 M8 immediately formatted (actual=$($m3.Range('M8').Text))"
 Check ($m3.Range('M9').Text -eq '10:00') "3월 M9 immediately formatted (actual=$($m3.Range('M9').Text))"

 # 2. Verify repeat-paste on 설정!B11 STILL preserves CutCopyMode while staying on 설정
 $cfg.Activate()
 $cfg.Range('F12').Copy()|Out-Null
 for($i=0;$i -lt 3;$i++){
  $cfg.Range('B11').PasteSpecial(-4163)|Out-Null
  Check ($xl.CutCopyMode -eq 1) "repeat paste B11 preserves CutCopyMode ($i)"
 }
 $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null

 # 3. UX #5: Ledger P2 integer guard works even with EnableEvents=False
 $xl.EnableEvents=$false
 $led.Range('B2').Value2=50000.5
 $xl.CalculateFullRebuild()
 Check ([string]$led.Range('P2').Value2 -ceq '금액 오류') "P2 flags fractional amount (actual=$($led.Range('P2').Value2))"
 $led.Range('B2').Value2=50000
 $xl.CalculateFullRebuild()
 Check ($led.Range('P2').Value2 -eq 50000) "P2 accepts integer amount (actual=$($led.Range('P2').Value2))"
 $xl.EnableEvents=$true

 # 4. UX #2 & #3: Monthly [h]:mm consistency and FitToPagesWide=1
 Check ($cfg.PageSetup.FitToPagesWide -eq 1) '설정 FitToPagesWide=1'
 Check ($led.PageSetup.FitToPagesWide -eq 1 -and $led.PageSetup.Orientation -eq 2) '급량 landscape FitToPagesWide=1'
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  Check ($sh.Range("F$($last+2)").NumberFormat -eq '[h]:mm' -and $sh.Range("F$($last+3)").NumberFormat -eq '[h]:mm') "${m}월 F under/over [h]:mm"
  Check ($sh.PageSetup.FitToPagesWide -eq 1 -and $sh.PageSetup.Orientation -eq 2) "${m}월 landscape FitToPagesWide=1"
 }

 # 5. All 161 non-empty cells in 설정!A1:K55 have zero text clipping
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 $seen=New-Object 'System.Collections.Generic.HashSet[string]'
 for($row=1;$row -le 55;$row++){
  for($col=1;$col -le 11;$col++){
   $cell=$cfg.Cells.Item($row,$col).MergeArea.Cells.Item(1,1)
   $addr=$cell.Address($false,$false)
   if(-not $seen.Add($addr)){continue}
   if([string]::IsNullOrEmpty([string]$cell.Text)){continue}
   $req=MeasureText $scratch $cell;$avail=[double]$cell.MergeArea.Height
   Check ($req -le $avail+0.1) "설정!$addr not clipped (req=$req avail=$avail)"
  }
 }
 $probe.Close($false);$probe=$null

 # 6. Regeneration preserves P2 integer guard
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null
 Check (([string]$led.Range('P2').Formula2).Contains('INT(IFERROR(B2:N2*1,0))')) 'reset preserves P2 integer guard'

 Write-Host "V33_UX_DOCS_PASS=$checks"
 $wb.Close($false);$wb=$null
}finally{if($probe){try{$probe.Close($false)}catch{}};if($wb){try{$wb.Close($false)}catch{}};if($xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $path).Hash -ine $ExpectedSha256){throw 'candidate changed'}
