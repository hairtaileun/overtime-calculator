#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Workbook,[Parameter(Mandatory)][string]$ExpectedSha256)
$ErrorActionPreference='Stop';$p=(Resolve-Path -LiteralPath $Workbook).Path
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate digest mismatch'}
$xl=$null;$wb=$null;$checks=0
function Check($ok,[string]$label){if(-not $ok){throw "FAIL $label"};$script:checks++}
function Near($v,[double]$e,[string]$label){Check ($null -ne $v -and ($v -is [double] -or $v -is [int]) -and [math]::Abs([double]$v-$e) -lt 1e-7) "$label actual=$v expected=$e"}
function RGB([int]$r,[int]$g,[int]$b){$r+256*$g+65536*$b}
function VerifyGrid($sh,[int]$last){
 for($r=1;$r -le $last;$r++){
  foreach($c in 'A','B','C','D','E','F','G','H'){
   $a=$sh.Range($c+$r)
   foreach($edge in 7,8,9,10){$b=$a.Borders.Item($edge);Check ($b.LineStyle -eq 1 -and $b.Weight -eq 2 -and $b.Color -eq 0) "$($sh.Name) $c$r thin black edge $edge"}
  }
  if($r -gt 1){
   $a=$sh.Range('A'+$r);$b=$sh.Range('B'+$r)
   if($b.Value2 -eq '휴일'){Check ($a.DisplayFormat.Interior.Color -eq (RGB 255 255 0) -and $a.DisplayFormat.Font.Color -eq (RGB 255 0 0)) "$($sh.Name) holiday $r"}
   else{Check ($a.DisplayFormat.Interior.Color -eq 16777215 -and $a.DisplayFormat.Font.Color -ne (RGB 255 0 0)) "$($sh.Name) ordinary date $r"}
   Check ($b.DisplayFormat.Interior.Color -eq 16777215) "$($sh.Name) B white $r"
   foreach($c in 'F','G','H'){Check ($sh.Range($c+$r).DisplayFormat.Interior.Color -eq 16777215) "$($sh.Name) $c$r white"}
  }
 }
}
function VerifySummary($sh,[int]$sum){
 Check ($sh.Range('E'+$sum).Value2 -ceq '인정초근' -and $sh.Range('G'+$sum).Value2 -ceq '인정급량') "$($sh.Name) captions"
 foreach($c in 'F','H'){
  $a=$sh.Range($c+$sum)
  Check ($a.Interior.Color -eq (RGB 198 239 206) -and $a.Font.Color -eq (RGB 0 97 0)) "$($sh.Name) $c good"
  foreach($r in ($sum+1),($sum+2)){
   $a=$sh.Range($c+$r);Check ($a.Interior.Color -eq (RGB 255 235 156) -and $a.Font.Color -eq (RGB 156 101 0)) "$($sh.Name) $c$r neutral"
  }
 }
}
function Outline($s,[int]$start,[int]$end){
 $range=$s.Range("L${start}:M${end}")
 foreach($edge in 7,8,9,10){$b=$range.Borders.Item($edge);Check ($b.LineStyle -eq 1 -and $b.Weight -eq -4138 -and $b.Color -eq 0) "$($s.Name) section $start-$end edge $edge"}
}
try{
 $xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;$sec=$xl.AutomationSecurity;$xl.AutomationSecurity=1
 $wb=$xl.Workbooks.Open($p,0,$true);$cfg=$wb.Worksheets.Item('설정');$s=$wb.Worksheets.Item('1월');$feb=$wb.Worksheets.Item('2월')
 Check ($cfg.Range('E13').Hyperlinks.Count -eq 1 -and $cfg.Range('E13').Hyperlinks.Item(1).Address -ceq 'https://github.com/hairtaileun/overtime-calculator') 'latest URL hyperlink'
 Check ($cfg.Range('E21').Value2 -match '01:30' -and $cfg.Range('E21').Value2 -match '총 제외시간') 'manual exclusion guidance'
 Check ($wb.Worksheets.Item('급량').ListObjects.Item('V33Ledger').ShowAutoFilter) 'ledger filter retained'
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item("$($m)월");$last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32};$actual=if($m -eq 2){29}else{$last}
  VerifyGrid $sh $actual;VerifySummary $sh ($last+1)
 }
 Check ($feb.Range('A30').Borders.Item(7).LineStyle -eq -4142 -and $feb.Range('A30').Borders.Item(9).LineStyle -eq -4142) 'nonleap reserved row not framed'
 # Actual Excel time parsing, direct override without clearing the cell format.
 $s.Range('B5').Value2='평일';$s.Range('C5').Formula='07:00';$s.Range('D5').Formula='20:00';$xl.CalculateFullRebuild()
 Check $s.Range('E5').HasFormula 'default exclusion is formula';Near $s.Range('E5').Value2 (1/24) 'ordinary default';Near $s.Range('F5').Value2 (3/24) 'baseline daily overtime'
 $s.Range('E5').Formula='01:30';$xl.CalculateFullRebuild()
 Check (-not $s.Range('E5').HasFormula) 'direct time overwrites formula';Near $s.Range('E5').Value2 (1.5/24) '01:30 parsed';Near $s.Range('F5').Value2 (2.5/24) 'extra 30m reduces overtime by 30m'
 Check ($s.Range('E5').NumberFormat -eq 'hh:mm' -and $s.Range('E5').Borders.Item(7).LineStyle -eq 1) 'time format and grid preserved'
 # Answer the user's precise Clear Formats case separately on a disposable test workbook.
 $s.Range('E5').ClearFormats();$s.Range('E5').Formula='02:00';$xl.CalculateFullRebuild()
 Near $s.Range('E5').Value2 (2/24) 'time after ClearFormats parsed';Near $s.Range('F5').Value2 (2/24) '2h total exclusion after ClearFormats'
 Write-Host "CLEAR_FORMATS_TIME_VALUE=$($s.Range('E5').Value2) RESULT=$($s.Range('F5').Value2) DISPLAY=$($s.Range('E5').Text)"
 $s.Range('B5').Value2='휴일';$xl.CalculateFullRebuild();Check $s.Range('E5').HasFormula 'day type restores formula';Near $s.Range('E5').Value2 0 'holiday reset exclusion'
 Check ($s.Range('A5').DisplayFormat.Interior.Color -eq (RGB 255 255 0) -and $s.Range('A5').DisplayFormat.Font.Color -eq (RGB 255 0 0) -and $s.Range('B5').DisplayFormat.Interior.Color -eq 16777215) 'manual holiday instantly recolors only date'
 $s.Range('B5').Value2='평일';$xl.CalculateFullRebuild();Near $s.Range('E5').Value2 (1/24) 'weekday restored'
 Check ($s.Range('A5').DisplayFormat.Interior.Color -eq 16777215) 'ordinary day instantly restored'
 # Four independent quarter configurations; active blocks have distinct thick outlines.
 foreach($h in '아니오','예'){foreach($q in '아니오','예'){
  $cfg.Range('B11').Value2=[string]$h;$cfg.Range('B10').Value2=[string]$q;$xl.CalculateFullRebuild()
  $hn=if($h -eq '예'){7}else{0};$qn=if($q -eq '예'){7}else{0};$mr=1+$hn+$qn
  foreach($m in 3,6,9,12){
   $sh=$wb.Worksheets.Item("$($m)월")
   if($hn){Outline $sh 1 7}
   if($qn){Outline $sh ($hn+1) ($hn+7)}
   Outline $sh $mr ($mr+1)
   for($r=$mr+2;$r -le 18;$r++){
    foreach($c in 'L','M'){
     $a=$sh.Range($c+$r);Check (-not $a.Value2 -and $a.DisplayFormat.Interior.Pattern -eq -4142) "$m $c$r blank"
     foreach($edge in 7,9,10){Check (($a.Borders.Item($edge).LineStyle -eq -4142) -or ($c -eq 'L' -and $edge -eq 7 -and $a.Borders.Item($edge).LineStyle -eq 1 -and $a.Borders.Item($edge).Weight -eq 2 -and $a.Borders.Item($edge).Color -eq 0)) "$m $c$r no residual $edge except K rail"}
    }
   }
  }
 }}
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2028,$true)|Out-Null;$xl.CalculateFullRebuild()
 Check ($feb.Range('A30').Value2 -is [double]) 'leap date present';VerifyGrid $feb 30
 foreach($m in 3,6,9,12){$sh=$wb.Worksheets.Item("$($m)월");Outline $sh 1 7;Outline $sh 8 14;Outline $sh 15 16}
 # Rollback and return to ordinary calendar on separate test copy.
 $failed=$xl.Run("'$($wb.Name)'!V33TestRollback",2027,3);Check $failed 'rollback hook'
 Check ($feb.Range('A30').Value2 -is [double] -and $feb.Range('A30').Borders.Item(7).Weight -eq 2) 'leap border on rollback'
 $xl.Run("'$($wb.Name)'!V33ApplyReset",2027,$true)|Out-Null;$xl.CalculateFullRebuild()
 Check (-not $feb.Range('A30').Value2 -and $feb.Range('A30').Borders.Item(7).LineStyle -eq -4142) 'nonleap border removed'
 $wb.Close($false);$wb=$null
 Write-Host "V33_V2_VISUAL_PASS=$checks"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}
finally{if($null -ne $wb){try{$wb.Close($false)}catch{}};if($null -ne $xl){try{$xl.AutomationSecurity=$sec;$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}}
if((Get-FileHash -LiteralPath $p).Hash -ine $ExpectedSha256){throw 'candidate changed'}
