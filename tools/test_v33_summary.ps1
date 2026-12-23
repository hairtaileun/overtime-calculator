#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$p=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=$null;$wb=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Last([int]$m){if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}}
function RGB([int]$r,[int]$g,[int]$b){$r+256*$g+65536*$b}
function Style($cell,[bool]$good,[string]$tag){
 $df=$cell.DisplayFormat;$fill=if($good){RGB 198 239 206}else{RGB 255 235 156};$font=if($good){RGB 0 97 0}else{RGB 156 101 0}
 Check ($df.Interior.Color -eq $fill -and $df.Font.Color -eq $font) "$tag style fill/font $($df.Interior.Color) $($df.Font.Color)"
 Check ($df.Font.Name -eq '맑은 고딕' -and $df.Font.Size -eq 11 -and $df.HorizontalAlignment -eq -4108) "$tag typography"
}
function Outline($sh,[int]$lo,[int]$hi,[string]$tag){
 $rng=$sh.Range("L${lo}:M${hi}");foreach($e in 7,8,9,10){$b=$rng.Borders.Item($e);Check ($b.LineStyle -eq 1 -and $b.Weight -eq -4138 -and $b.Color -eq 0) "$tag outline $lo-$hi $e"}
}
function VerifyLayout([string]$tag){
 $cfg=$wb.Worksheets.Item('설정');$h=$cfg.Range('B11').Value2 -eq '예';$q=$cfg.Range('B10').Value2 -eq '예'
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("$($m)월");$end=(Last $m)+4;$r=1;$labels=@()
  if($m%3 -eq 0 -and $h){
   Outline $sh $r ($r+6) "$tag $m hours"; $labels+= @('분기상한',"$($m-2)월","$($m-1)월","$($m)월",'분기초근합계','분기미달','분기초과')
   Style $sh.Range('M'+($r+4)) $true "$tag hours total";Style $sh.Range('M'+($r+5)) $false "$tag hours under";Style $sh.Range('M'+($r+6)) $false "$tag hours over"
   Check ($sh.Range('M'+($r+6)).NumberFormat -eq '[h]:mm') 'hours format';$r+=7
  }
  if($m%3 -eq 0 -and $q){
   Outline $sh $r ($r+6) "$tag $m meal"; $labels+= @('분기급량상한',"$($m-2)월","$($m-1)월","$($m)월",'분기급량합계','분기급량미달','분기급량초과')
   Style $sh.Range('M'+($r+4)) $true "$tag meals total";Style $sh.Range('M'+($r+5)) $false "$tag meals under";Style $sh.Range('M'+($r+6)) $false "$tag meals over"
   Check ($sh.Range('M'+($r+6)).NumberFormat -eq '0') 'meal format';$r+=7
  }
  Outline $sh $r ($r+1) "$tag $m month";Style $sh.Range('M'+($r+1)) $true "$tag $m accepted";$labels+=@('월상한시간','월인정시간')
  Check ($sh.Range('M'+($r+1)).NumberFormat -eq '[h]:mm') 'month time format'
  for($i=1;$i -le $labels.Count;$i++){Check ($sh.Range('L'+$i).Value2 -ceq $labels[$i-1]) "$tag $m label $i"}
  if($m%3 -eq 0){for($i=$labels.Count+1;$i -le 18;$i++){foreach($c in 'L','M'){$a=$sh.Range($c+$i);Check (($null -eq $a.Value2 -or $a.Value2 -eq '') -and $a.DisplayFormat.Interior.Pattern -eq -4142) "$tag $m $c$i empty";foreach($edge in 7,9,10){Check (($a.Borders.Item($edge).LineStyle -eq -4142) -or ($c -eq 'L' -and $edge -eq 7 -and $a.Borders.Item($edge).LineStyle -eq 1 -and $a.Borders.Item($edge).Weight -eq 2 -and $a.Borders.Item($edge).Color -eq 0)) "$tag $m $c$i residual border except K rail"}}}}
  Check ($sh.Range('G'+$end).Value2 -eq '발생급량') "$tag $m raw meal label"
 }
}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($p,0,$true);$cfg=$wb.Worksheets.Item('설정');VerifyLayout 'default'
 foreach($a in '아니오','예'){foreach($b in '아니오','예'){$cfg.Range('B11').Value2=[string]$a;$cfg.Range('B10').Value2=[string]$b;$xl.CalculateFullRebuild();VerifyLayout "$a/$b"}}
 # Count every actual holiday across all months, using a mix of valid single-start and complete records.
 $expected=@{};foreach($m in 1..12){$sh=$wb.Worksheets.Item("$($m)월");$n=0;$last=Last $m
  for($r=2;$r -le $last;$r++){if($sh.Range('A'+$r).Value2 -isnot [double]){continue};$sh.Range('C'+$r).Value2=([double]0);if($r%2 -eq 0){$sh.Range('D'+$r).Value2=(9/24)};if($sh.Range('B'+$r).Value2 -eq '휴일'){$n++}}
  $expected[$m]=$n
 }
 foreach($mode in '예','아니오','예'){$cfg.Range('B6').Value2=[string]$mode;$xl.CalculateFullRebuild();foreach($m in 1..12){$sh=$wb.Worksheets.Item("$($m)월");$r=(Last $m)+4;$v=$sh.Range('F'+$r).Value2;$label=$sh.Range('E'+$r).Value2;if($mode -eq '예'){Check ($v -eq $expected[$m] -and $label -eq '휴근') "count all holidays $m $v expected=$($expected[$m])"}else{Check ($v -eq '' -and $label -eq '') "hide duty $m"}}}
 Check (($expected.Values|Measure-Object -Sum).Sum -eq 119) 'all 119 holidays'
 # Bypass validation to challenge formula guards, then explicitly restore via regeneration.
 $xl.EnableEvents=$false;$s=$wb.Worksheets.Item('1월');$s.Range('C2:D32').ClearContents();$s.Range('B2:B12').Value2='휴일';$s.Range('E2:E12').Value2=[double]0
 $s.Range('C2').Value2=(9/24);$s.Range('D2').Value2=(18/24) # valid complete
 $s.Range('C3').Value2=(9/24) # valid single start
 $s.Range('D4').Value2=(18/24) # no start
 $s.Range('C5').Value2=(9/24);$s.Range('D5').Value2=(9/24) # equal
 $s.Range('C6').Value2=(9/24);$s.Range('D6').Value2=(8/24) # reversed
 $s.Range('C7').Value2='bad';$s.Range('D7').Value2=(18/24)
 $s.Range('C8').Formula='=NA()';$s.Range('D8').Value2=(18/24)
 $s.Range('C9').Value2=(9/24);$s.Range('E9').Value2=(-1/24)
 $s.Range('C10').Value2=(9/24+1/86400)
 $s.Range('C11').Value2=(9/24);$s.Range('D11').Value2=(18/24);$s.Range('A11').ClearContents()
 $s.Range('C12').Value2=(9/24);$s.Range('D12').Value2=(18/24);$s.Range('B12').Value2='평일'
 $xl.CalculateFullRebuild();Check ($s.Range('F36').Value2 -eq 2) "invalid duty rows excluded: $($s.Range('F36').Value2)"
 $xl.EnableEvents=$true;$xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;$xl.CalculateFullRebuild();VerifyLayout 'leap reset'
 $feb=$wb.Worksheets.Item('2월');$feb.Range('B30').Value2='휴일';$feb.Range('C30').Value2=(9/24);$xl.CalculateFullRebuild();Check ($feb.Range('F34').Value2 -eq 1) 'leap Feb29 counts'
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null;$xl.CalculateFullRebuild();VerifyLayout 'nonleap reset'
 Check ($feb.Range('F34').Value2 -eq 0 -and $feb.Range('A30').Value2 -eq $null) 'nonleap no nonexistent duty'
 $wb.Close($false);$wb=$null;Write-Host "V33_SUMMARY_PASS=$checks"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate changed'}