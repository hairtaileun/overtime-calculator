#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$p=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=$null;$wb=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function CompareCell($a,$b,[string]$label,[bool]$quarter){
 foreach($prop in 'Name','Size','Color','Bold'){Check ($a.Font.$prop -eq $b.Font.$prop) "$label font $prop $($a.Font.$prop) / $($b.Font.$prop)"}
 foreach($prop in 'HorizontalAlignment','VerticalAlignment','NumberFormat'){Check ($a.$prop -ceq $b.$prop) "$label $prop"}
 Check ($a.Interior.Color -eq $b.Interior.Color) "$label fill"
 if($quarter){return}
 foreach($e in 7,8,9,10){
  $aa=$a.Borders.Item($e);$bb=$b.Borders.Item($e)
  Check ($aa.LineStyle -eq $bb.LineStyle) "$label border $e"
  if($bb.LineStyle -ne -4142){Check ($aa.Color -eq $bb.Color -and $aa.Weight -eq $bb.Weight) "$label border color/weight $e"}
 }
}
function Verify($tag){
 $ref=$wb.Worksheets.Item('1월');$cfg=$wb.Worksheets.Item('설정')
 $h=if($cfg.Range('B11').Value2 -eq '예'){8}else{0};$q=if($cfg.Range('B10').Value2 -eq '예'){8}else{0};$mr=1+$h+$q;$last=$mr+1
 foreach($m in 1..12){
  $s=$wb.Worksheets.Item("$($m)월");$quarter=($m%3 -eq 0);$r=if($quarter){$mr}else{1}
  foreach($c in 'L','M'){
   Check ([math]::Abs($s.Columns.Item($c).ColumnWidth-$ref.Columns.Item($c).ColumnWidth) -lt 0.0001) "$tag $m $c width"
   CompareCell $s.Range($c+$r) $ref.Range($c+'1') "$tag $m $c monthly limit" $quarter
   CompareCell $s.Range($c+($r+1)) $ref.Range($c+'2') "$tag $m $c monthly accepted" $quarter
  }
  if(-not $quarter){continue}
  for($i=1;$i -le 18;$i++){
   foreach($c in 'L','M'){
    $a=$s.Range($c+$i);$df=$a.DisplayFormat
    Check ($df.Font.Size -eq 11 -and $df.Font.Name -eq '맑은 고딕' -and $df.Font.Color -eq $ref.Range('L1').Font.Color) "$tag $m $c$i font"
    Check ($df.HorizontalAlignment -eq -4108 -and $df.VerticalAlignment -eq -4108) "$tag $m $c$i alignment"
    if($i -le $last){
     $bold=($i -eq $last -or ($h -eq 8 -and $i -eq 5) -or ($q -eq 8 -and $i -eq $h+5))
     Check ($df.Font.Bold -eq $bold) "$tag $m $c$i bold"
     $template=if($bold){$ref.Range('L2')}else{$ref.Range('L1')}
     Check ($df.Interior.Color -eq $template.Interior.Color) "$tag $m $c$i fill"
     foreach($e in 7,8,9,10){
      $b=$df.Borders.Item($e);$want=($e -in 8,9 -or ($c -eq 'L' -and $e -eq 7) -or ($c -eq 'M' -and $e -eq 10))
      if($want){
       $start=($i -eq 1 -or $i -eq $mr -or ($q -eq 8 -and $i -eq $h+1))
       $end=($i -eq $last -or ($h -eq 8 -and $i -eq 8) -or ($q -eq 8 -and $i -eq $h+8))
       $thick=($e -in 7,10 -or ($e -eq 8 -and $start) -or ($e -eq 9 -and $end))
       $weight=if($thick){4}else{2};$color=if($thick){0}else{$ref.Range('L1').Borders.Item(8).Color}
       Check ($b.LineStyle -eq 1 -and $b.Weight -eq $weight -and $b.Color -eq $color) "$tag $m $c$i border $e"
      }
      else{Check ($b.LineStyle -eq -4142) "$tag $m $c$i none $e"}
     }
    }else{
     Check ($df.Interior.Pattern -eq -4142) "$tag $m $c$i blank fill"
     if($i -gt $last+1){foreach($e in 7,8,9,10){Check ($df.Borders.Item($e).LineStyle -eq -4142) "$tag $m $c$i blank border $e"}}
    }
   }
  }
  Check ($s.Range('L'+$mr).Value2 -eq '월상한시간' -and $s.Range('L'+($mr+1)).Value2 -eq '월인정시간') "$tag $m label order"
 }
}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($p,0,$true);$cfg=$wb.Worksheets.Item('설정');Verify 'open'
 foreach($h in '아니오','예'){foreach($q in '아니오','예'){
  $cfg.Range('B11').Value2=$h;$cfg.Range('B10').Value2=$q;$xl.CalculateFullRebuild();Verify "$h/$q"
 }}
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;$xl.CalculateFullRebuild();Verify 'reset'
 $wb.Close($false);$wb=$null
 Write-Host "V33_QUARTER_STYLE_PASS=$checks"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate changed'}
