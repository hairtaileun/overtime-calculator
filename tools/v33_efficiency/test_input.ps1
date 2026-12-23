param([string]$Original,[string]$Workbook,[string]$Root)
$ErrorActionPreference='Stop'
$script:checks=0
function Check($v,[string]$lab){if(-not $v){throw "FAIL $lab"};$script:checks++}
function OpenCopy($path){
 $script:copy=Join-Path $Root ('probe-'+[guid]::NewGuid()+'.xlsm')
 Copy-Item -LiteralPath $path -Destination $script:copy
 $script:wb=$xl.Workbooks.Open($script:copy,0,$false)
 $script:cfg=$wb.Worksheets.Item('설정');$script:led=$wb.Worksheets.Item('급량')
}
function CloseCopy {$xl.EnableEvents=$false;$xl.CutCopyMode=0;$wb.Close($false);$xl.EnableEvents=$true;Remove-Item -LiteralPath $script:copy -Force}
function Paste3($from,$dest,[int]$kind,[string]$tag){
 Write-Host "PASTE_START $tag"
 $from.Worksheet.Activate();$from.Copy()
 for($i=0;$i -lt $dest.Count;$i++){
  $rg=$dest[$i];$rg.Worksheet.Activate();$rg.PasteSpecial($kind)
  Check ($xl.CutCopyMode -eq 1) "$tag paste $($i+1) lost active copy (mode=$($xl.CutCopyMode))"
  Check ([string]$rg.Cells.Item(1,1).Value2 -ceq [string]$from.Cells.Item(1,1).Value2) "$tag paste actual value"
 }
 Write-Host "PASTE3_PASS $tag"
 $xl.CutCopyMode=0
 $xl.Calculate()
 $dest[-1].Offset(1,0).Select()
}
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1
try{
 Write-Host "Excel=$($xl.Version) interactive=$([Environment]::UserInteractive) session=$([Diagnostics.Process]::GetCurrentProcess().SessionId)"
 OpenCopy $Workbook
 $m=$wb.Worksheets.Item('1월')
 # Verify every standard input type initially requires no presentation repair.
 $bad=0;$seen=@{}
 foreach($sh in @($cfg,$led)+@(1..12|ForEach-Object{$wb.Worksheets.Item("${_}월")})){
  $rg=if($sh.Name -eq '설정'){'B1:B11'}elseif($sh.Name -eq '급량'){'A2:N30,Q2:Q30'}else{'B2:E5,I2:K5'}
  foreach($c in $sh.Range($rg).Cells){
   $damaged=$xl.Run("'$($wb.Name)'!V33AppearanceDamaged",$sh,$c)
   if($damaged){$bad++;$key="$($sh.Name -replace '^\d+월$','월')-$($c.Column)-$($c.Row -eq 30)";if(-not $seen.ContainsKey($key)){$seen[$key]=$true;try{$dv="$($c.Validation.Type)/$($c.Validation.Formula1)/$($c.Validation.AlertStyle)/$($c.Validation.ShowInput)/$($c.Validation.ShowError)"}catch{$dv='none'};Write-Host "STYLE_FALSE_POSITIVE $($sh.Name)!$($c.Address()) fmt=$($c.NumberFormat) align=$($c.HorizontalAlignment)/$($c.VerticalAlignment)/$($c.WrapText) font=$($c.Font.Name)/$($c.Font.Size)/$($c.Font.Color)/$($c.Font.Bold)/$($c.Font.Italic)/$($c.Font.Underline)/$($c.Font.Strikethrough) orient=$($c.Orientation)/$($c.IndentLevel)/$($c.ShrinkToFit) diag=$($c.Borders.Item(5).LineStyle)/$($c.Borders.Item(6).LineStyle) fill=$($c.Interior.Pattern)/$($c.Interior.Color) top=$($c.Borders.Item(8).Color) left=$($c.Borders.Item(7).Color) right=$($c.Borders.Item(10).Color)/$($c.Borders.Item(10).Weight) CF=$($c.FormatConditions.Count) DV=$dv"}}
   $script:checks++
  }
 }
 if($bad -gt 0){throw "canonical input appearance flagged $bad"}
 foreach($kind in -4163,-4104){
  foreach($month in 1..12){
   $sh=$wb.Worksheets.Item("${month}월")
   $sh.Range('C2').Value2=6/24
   Paste3 $sh.Range('C2') @($sh.Range('C3'),$sh.Range('C4'),$sh.Range('C5')) $kind "$month time $kind"
   $sh.Range('I2').Value2='memo' 
   Paste3 $sh.Range('I2') @($sh.Range('I3'),$sh.Range('I4'),$sh.Range('I5')) $kind "$month memo $kind"
   $sh.Range('J2').Value2=[string]$led.Range('A2').Value2;$sh.Range('K2').Value2=1000.0
   Paste3 $sh.Range('J2:K2') @($sh.Range('J3:K3'),$sh.Range('J4:K4'),$sh.Range('J5:K5')) $kind "$month vendor amount $kind"
   foreach($row in 3..5){Check ($sh.Range("K$row").Value2 -eq 1000) "$month amount value $row"}
  }
  $led.Range('B2').Value2=7000.0
  Paste3 $led.Range('B2') @($led.Range('C2'),$led.Range('D2'),$led.Range('E2')) $kind "ledger amount $kind"
  Paste3 $led.Range('A2') @($led.Range('A2'),$led.Range('A2'),$led.Range('A2')) $kind "same vendor $kind"
  $led.Range('Q2').Value2='memo'
  Paste3 $led.Range('Q2') @($led.Range('Q2'),$led.Range('Q2'),$led.Range('Q2')) $kind "ledger memo $kind"
  $cfg.Range('B2').Value2=8.0
  Paste3 $cfg.Range('B2') @($cfg.Range('B2'),$cfg.Range('B2'),$cfg.Range('B2')) $kind "same setting $kind"
  $cfg.Range('G11').Copy()
  for($i=0;$i -lt 3;$i++){$cfg.Range('B10').PasteSpecial($kind);Check ($xl.CutCopyMode -eq 1) "same switch $kind repeat $i"}
  $xl.CutCopyMode=0;$xl.Calculate();$cfg.Range('A1').Select()
 }
 # Cross-sheet valid repeated paste
 $m.Range('C2').Value2=7/24
 Paste3 $m.Range('C2') @($wb.Worksheets.Item('2월').Range('C2'),$wb.Worksheets.Item('3월').Range('C2'),$wb.Worksheets.Item('4월').Range('C2')) -4163 'cross-sheet'
 # Full paste deliberately imported foreign styles: clipboard stays alive, then restored.
 $m.Activate();$stage=$m.Range('S100');$stage.Value2=7/24;$stage.NumberFormat='0.000';$stage.Interior.Color=255;$stage.Font.Bold=$true
 Paste3 $stage @($m.Range('C10'),$m.Range('C11'),$m.Range('C12')) -4104 'foreign format'
 foreach($r in 10..12){$c=$m.Range("C$r");Check ($c.NumberFormat -eq 'hh:mm' -and -not $c.Font.Bold -and $c.Interior.Pattern -eq -4142 -and $c.Validation.ShowError) "foreign format recovered $r"}
 # Actual change of switch using paste (not just same value)
 $cfg.Activate();$cfg.Range('G12').Copy()
 for($i=0;$i -lt 3;$i++){$cfg.Range('B11').PasteSpecial(-4163);Check ($xl.CutCopyMode -eq 1) "actual switch repeat $i"}
 $xl.CutCopyMode=0;$xl.Calculate();$cfg.Range('A1').Select()
 $q=$wb.Worksheets.Item('3월');Check ($q.Range('L1').Value2 -eq '분기상한' -and $q.Range('M2').NumberFormat -eq '[h]:mm') 'summary restored when copy ends'
 # Direct ClearFormats + time entry recovery
 $m.Range('E2').ClearFormats();$m.Range('E2').Value2=2/24
 Check ($m.Range('E2').NumberFormat -eq 'hh:mm' -and $m.Range('E2').Validation.ShowError) 'manual exclusion restored'
 Check ($xl.ScreenUpdating) 'screen updating remains enabled'
 CloseCopy
 Write-Host "INPUT_NATIVE_PASS $script:checks"
 # Latency is a separate measurement; functional checks already completed.
 try { foreach($path in @($Original,$Workbook)){
  OpenCopy $path;$m=$wb.Worksheets.Item('1월')
  foreach($pair in @(@('time',$m.Range('C2'),(6/24),(7/24)),@('memo',$m.Range('I2'),'a','b'),@('ledger',$led.Range('B2'),1000.0,2000.0),@('monthly cap',$cfg.Range('B3'),66.0,67.0))){
   $times=@();for($i=0;$i -lt 30;$i++){$sw=[Diagnostics.Stopwatch]::StartNew();$value=$pair[2+($i%2)];if($value -is [string]){$pair[1].Value2=[string]$value}else{$pair[1].Value2=[double]$value};$sw.Stop();$times+=$sw.Elapsed.TotalMilliseconds}
   $median=($times|Sort-Object)[15];Write-Host "LATENCY $([IO.Path]::GetFileName($path)) $($pair[0]) $median ms"
  }
  CloseCopy
 } }catch{Write-Host "LATENCY_MEASUREMENT_LIMIT $_";try{CloseCopy}catch{}}
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($wb){try{$wb.Close($false)}catch{}};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
