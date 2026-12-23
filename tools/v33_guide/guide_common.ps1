$ErrorActionPreference='Stop'
function RGB([int]$r,[int]$g,[int]$b){return $r+256*$g+65536*$b}
function SetText($sh,[string]$addr,[string]$value){$sh.Range($addr).Value2=[string]$value}
function SetWidthPoints($col,[double]$target){
 $lo=0.1;$hi=255.0
 for($i=0;$i -lt 18;$i++){$mid=($lo+$hi)/2;$col.ColumnWidth=$mid;if([double]$col.Width -le $target){$lo=$mid}else{$hi=$mid}}
 $col.ColumnWidth=$lo
 if([double]$col.Width -gt $target+0.1 -or [double]$col.Width -lt $target-2.0){throw "measurement width mismatch $($col.Width) vs $target"}
}
function MeasureText($scratch,$cell){
 $a=$cell.MergeArea;$t=[string]$cell.Text
 if($t -match '^#+$'){throw "display overflow $($cell.Address())"}
 if([string]::IsNullOrEmpty($t)){return 0.0}
 $q=$scratch.Range('A1');$null=$q.Clear();$q.NumberFormat='@';$q.Value2=[string]$t;$q.Font.Name=[string]$cell.Font.Name;$q.Font.Size=[double]$cell.Font.Size;$q.Font.Bold=[bool]$cell.Font.Bold;$q.Font.Italic=[bool]$cell.Font.Italic
 $q.HorizontalAlignment=$cell.HorizontalAlignment;$q.VerticalAlignment=-4108;$q.WrapText=[bool]$cell.WrapText;$q.ShrinkToFit=$false;$q.IndentLevel=$cell.IndentLevel
 $q.EntireRow.RowHeight=15
 # Unmerged probe is at least three points narrower, allowing for padding and rounding.
 SetWidthPoints $q.EntireColumn ([double]$a.Width-3)
 if(-not $q.WrapText){$null=$q.EntireColumn.AutoFit();if([double]$q.EntireColumn.Width -gt [double]$a.Width+0.1){throw "unwrapped text does not fit $($cell.Address()) required=$($q.EntireColumn.Width) actual=$($a.Width) text=$t"}}
 $null=$q.EntireRow.AutoFit()
 return [double]$q.RowHeight
}
function GetGuideAddresses($manifest){
 $items=[System.Collections.Generic.List[string]]::new();foreach($prop in $manifest.top.PSObject.Properties){$items.Add($prop.Name)}
 $items.Add('E13')
 foreach($r in $manifest.rows){
  switch($r.kind){
   'pair' {$items.Add("E$($r.row)");$items.Add("F$($r.row)")}
   {$_ -in 'table','tableHeader'} {foreach($c in 'E','F','G','H','I','J','K'){$items.Add("$c$($r.row)")}}
   default {$items.Add("E$($r.row)")}
  }
 }
 return $items
}
function AssertGuideFit($sheet,$scratch,$manifest){
 $checks=0; $minMargin=1000.0
 foreach($addr in (GetGuideAddresses $manifest)){
  $c=$sheet.Range($addr);$required=MeasureText $scratch $c;$available=[double]$c.MergeArea.Height;$margin=$available-$required
  if($margin -lt -0.1){throw "CLIPPED $addr required=$required available=$available text=$($c.Text)"}
  $minMargin=[Math]::Min($minMargin,$margin);$checks++
  Write-Host "FIT $addr required=$required height=$available margin=$margin"
 }
 # Preserve and check the existing settings/preset values and labels as rendered.
 foreach($addr in @((1..15|ForEach-Object{"A$_";"B$_"}))+@((1..12|ForEach-Object{"E$_";"F$_";"G$_"}))){
  $c=$sheet.Range($addr);if([string]::IsNullOrEmpty([string]$c.Text)){throw "empty setting $addr"};$required=MeasureText $scratch $c;$avail=[double]$c.MergeArea.Height
  if($required -gt $avail+0.1){throw "existing text clipped $addr required=$required height=$avail"};$checks++
 }
 Write-Host "GUIDE_FIT_PASS $checks minimumGuideVerticalMargin=$minMargin"
}
