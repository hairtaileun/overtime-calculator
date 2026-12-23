param([string]$Original,[string]$Workbook,[string]$Manifest)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
$doc=Get-Content -Raw -Encoding UTF8 -LiteralPath $Manifest|ConvertFrom-Json
Copy-Item -LiteralPath $Original -Destination $Workbook -Force
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$false);$s=$wb.Worksheets.Item('설정')
 # Only existing description cells and the reserved guide area are changed.
 foreach($prop in $doc.top.PSObject.Properties){SetText $s $prop.Name $prop.Value}
 $s.Range('E14:K54').UnMerge();$s.Range('E14:K54').Clear()
 $block=$s.Range('E14:K54');$block.Font.Name='맑은 고딕';$block.Font.Size=10;$block.Font.Color=(RGB 35 48 61);$block.VerticalAlignment=-4108;$block.HorizontalAlignment=-4131;$block.WrapText=$true;$block.ShrinkToFit=$false
 foreach($r in $doc.rows){
  $n=[int]$r.row; $line=$s.Range("E${n}:K${n}")
  switch([string]$r.kind){
   'pair' {
    $label=$s.Range("E$n");$label.Font.Bold=$true;$label.Interior.Color=(RGB 245 247 249)
    $s.Range("F${n}:K${n}").Merge();SetText $s "E$n" $r.label;SetText $s "F$n" $r.text
    $line.Borders.Item(9).LineStyle=1;$line.Borders.Item(9).Weight=2;$line.Borders.Item(9).Color=(RGB 218 224 229)
   }
   {$_ -in 'tableHeader','table'} {
    $line.NumberFormat='@';$line.HorizontalAlignment=-4108
    $idx=0;foreach($c in 'E','F','G','H','I','J','K'){
     $value=[string]$r.values[$idx];$cell=$s.Range("$c$n")
     if($r.kind -eq 'table' -and $c -in 'F','G','H','I'){
      $hm=$value.Split(':');$cell.NumberFormat='hh:mm';$cell.Value2=([double]$hm[0]*60+[double]$hm[1])/1440
     }elseif($r.kind -eq 'table' -and $c -in 'J','K'){
      $cell.NumberFormat='0';$cell.Value2=[double]$value
     }else{SetText $s "$c$n" $value}
     $idx++
    }
    $line.Borders.LineStyle=1;$line.Borders.Weight=2;$line.Borders.Color=(RGB 200 207 213)
    if($r.kind -eq 'tableHeader'){$line.Interior.Color=(RGB 235 240 245);$line.Font.Bold=$true}
   }
   default {
    $line.Merge();SetText $s "E$n" $r.text
    if($r.kind -in 'title','section'){$line.Interior.Color=(RGB 235 240 245);$line.Font.Bold=$true}
    if($r.kind -eq 'title'){$line.Font.Size=11}
    if($r.kind -eq 'caption'){$line.Font.Bold=$true}
   }
  }
 }
 # Native Excel AutoFit measurement on an unmerged cell with identical font and
 # slightly narrower width. Preserve the height of the original A1:B15 area.
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 foreach($r in $doc.rows){
  $n=[int]$r.row
  $addresses=if($r.kind -eq 'pair'){@("E$n","F$n")}elseif($r.kind -in 'tableHeader','table'){@('E','F','G','H','I','J','K'|ForEach-Object{"$_$n"})}else{@("E$n")}
  $required=0.0;foreach($addr in $addresses){$required=[Math]::Max($required,(MeasureText $scratch ($s.Range($addr))))}
  if($n -gt 15){$s.Rows.Item($n).RowHeight=[Math]::Max(22.0,[Math]::Ceiling($required+6))}
 }
 AssertGuideFit $s $scratch $doc
 $probe.Close($false);$probe=$null
 $wb.Activate();$s.Activate();$s.Range('B1').Select();$xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "GUIDE_BUILT $((Get-FileHash -LiteralPath $Workbook).Hash) size=$((Get-Item -LiteralPath $Workbook).Length)"
}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
