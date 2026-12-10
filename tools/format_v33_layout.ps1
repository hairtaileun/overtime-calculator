#Requires -Version 7.0
param([Parameter(Mandatory)][string]$Source,[Parameter(Mandatory)][string]$Output)
$ErrorActionPreference='Stop'
$src=(Resolve-Path -LiteralPath $Source).Path
$dst=[IO.Path]::GetFullPath($Output)
if((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ine 'b4be2858f9bdd91cd620f5e90ac99c6b746dd15bb656346cb6dfe7c13cf36cec'){throw 'unexpected original workbook'}
if(Test-Path -LiteralPath $dst){throw 'output already exists'}
[IO.Directory]::CreateDirectory((Split-Path -Parent $dst))|Out-Null
Copy-Item -LiteralPath $src -Destination $dst
$xl=$null;$wb=$null;$security=$null;$success=$false
function Check($ok,[string]$message){if(-not $ok){throw "FAIL: $message"}}
function Fit-Column($sh,[string]$col,[double]$min,[double]$max,[int]$last){
 $r=$sh.Range($col+'1:'+$col+$last)
 $r.Columns.AutoFit()|Out-Null
 $w=[double]$r.ColumnWidth
 $r.ColumnWidth=[Math]::Min($max,[Math]::Max($min,$w+1.5))
 if($w+1.5 -gt $max){$r.WrapText=$true}
}
function Snapshot-VBA($book){
 $out=@{}
 foreach($comp in $book.VBProject.VBComponents){
  $cm=$comp.CodeModule
  $out[[string]$comp.Name]=if($cm.CountOfLines){[string]$cm.Lines(1,$cm.CountOfLines)}else{''}
 }
 return $out
}
function Text-Check($sh,[string]$address){
 $r=$sh.Range($address)
 $t=[string]$r.Text
 Check (-not ($t -match '^#{3,}$')) ("display overflow "+$sh.Name+"!"+$address)
}
function LastRow([int]$m){if($m -eq 2){return 30};if($m -in 4,6,9,11){return 31};return 32}
try{
 $xl=New-Object -ComObject Excel.Application
 $xl.DisplayAlerts=$false;$xl.Visible=$false
 $security=$xl.AutomationSecurity;$xl.AutomationSecurity=3
 $wb=$xl.Workbooks.Open($dst)
 $before=Snapshot-VBA $wb
 $xl.EnableEvents=$false
 $xl.Calculation=-4135
 # Native Cut updates all direct formula references throughout the workbook.
 foreach($m in 1,2,4,5,7,8,10,11){
  $sh=$wb.Worksheets.Item($m.ToString()+'월')
  Check ($xl.WorksheetFunction.CountA($sh.Range('L1:M2')) -eq 0) "empty destination $m"
  Check ($sh.Range('L17').Value2 -eq '월상한시간' -and $sh.Range('L18').Value2 -eq '월인정시간') "source labels $m"
  $sh.Range('L17:M18').Cut($sh.Range('L1:M2'))|Out-Null
  Check ($xl.WorksheetFunction.CountA($sh.Range('L17:M18')) -eq 0) "old range cleared $m"
 }
 $xl.CutCopyMode=0
 # Consistent minimum widths across the twelve months. Fit actual headers,
 # stored attendance, time/amount formats, notes and the quarter status text.
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월')
  $last=(LastRow $m)+5
  $limits=@{A=@(13,24);B=@(13,24);C=@(13,24);D=@(13,24);E=@(13,24);F=@(13,24);G=@(13,24);H=@(13,24);I=@(24,36);J=@(18,34);K=@(15,24);L=@(20,30);M=@(18,30)}
  foreach($col in 'A','B','C','D','E','F','G','H','I','J','K','L','M'){
   Fit-Column $sh $col $limits[$col][0] $limits[$col][1] $last
  }
  $sh.Range('I2:J'+(LastRow $m)).WrapText=$true
  $sh.Range('A1:M'+$last).Rows.AutoFit()|Out-Null
 }
 $ledger=$wb.Worksheets.Item('급량')
 $end=[Math]::Max(2,[int]$ledger.UsedRange.Row+[int]$ledger.UsedRange.Rows.Count-1)
 foreach($col in 'A','B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q'){
  $min=if($col -eq 'A'){20}elseif($col -eq 'Q'){30}else{15}
  $max=if($col -in 'A','Q'){40}else{24}
  Fit-Column $ledger $col $min $max $end
 }
 $ledger.Range('A2:A'+$end).WrapText=$true
 $ledger.Range('Q2:Q'+$end).WrapText=$true
 $ledger.Range('A1:Q'+$end).Rows.AutoFit()|Out-Null
 $cfg=$wb.Worksheets.Item('설정')
 # Keep the examples compact; long instructions span unused cells to the
 # right rather than forcing the example-label column to become enormous.
 foreach($pair in @(@('A',19),@('B',14),@('C',15),@('D',4),@('E',17),@('F',13),@('G',4),@('H',17),@('I',13),@('J',4),@('K',48))){
  $cfg.Range($pair[0]+':'+$pair[0]).ColumnWidth=[double]$pair[1]
 }
 $cfg.Range('K11:K16').WrapText=$true
 $cfg.Range('E11:K16').Rows.AutoFit()|Out-Null
 foreach($row in 1,3,4,5,6,7,8,9,10,18,19,20,22,23,24,26,27,28,29,30,31){
  $left=$cfg.Range('E'+$row)
  if([string]::IsNullOrEmpty([string]$left.Value2)){continue}
  Check ($xl.WorksheetFunction.CountA($cfg.Range('F'+$row+':K'+$row)) -eq 0) "safe note merge $row"
  $note=$cfg.Range('E'+$row+':K'+$row)
  $note.Merge()|Out-Null
  $note.WrapText=$true
  # Wide merged area; use a minimum 3 lines for every long instruction,
  # avoiding Excel's unreliable merged-cell AutoFit.
  $len=([string]$left.Value2).Length
  $height=if($len -gt 105){60}elseif($len -gt 55){45}else{24}
  $note.RowHeight=[Math]::Max([double]$note.RowHeight,$height)
 }
 $xl.Calculation=-4105
 $xl.CalculateFullRebuild()
 $wb.Save()
 $wb.Close($false);$wb=$null
 $wb=$xl.Workbooks.Open($dst,0,$true)
 Check ($wb.Worksheets.Count -eq 14) 'sheet count'
 $after=Snapshot-VBA $wb
 Check ($before.Count -eq $after.Count) 'VBA component count'
 foreach($key in $before.Keys){Check ($after.ContainsKey($key) -and $after[$key] -ceq $before[$key]) "VBA unchanged $key"}
 for($m=1;$m -le 12;$m++){
  $sh=$wb.Worksheets.Item($m.ToString()+'월')
  $row=if($m%3 -eq 0){17}else{1}
  Check ($sh.Range('L'+$row).Value2 -eq '월상한시간') "cap label $m"
  Check ($sh.Range('L'+($row+1)).Value2 -eq '월인정시간') "accepted label $m"
  Check ($sh.Range('M'+$row).HasFormula -and $sh.Range('M'+($row+1)).HasFormula) "summary formulas $m"
  if($m%3 -ne 0){Check ($xl.WorksheetFunction.CountA($sh.Range('L17:M18')) -eq 0) "empty former panel $m"}
  foreach($col in 'A','B','C','D','E','F','G','H','I','J','K','L','M'){
   foreach($r in 1..((LastRow $m)+5)){Text-Check $sh ($col+$r)}
  }
 }
 foreach($sh in $wb.Worksheets){
  $errors=$null
  try{$errors=$sh.UsedRange.SpecialCells(-4123,16)}catch{}
  Check ($null -eq $errors) "no formula errors $($sh.Name)"
 }
 $wb.Close($false);$wb=$null
 $success=$true
 Write-Host ('LAYOUT_CANDIDATE_SHA256='+ (Get-FileHash -LiteralPath $dst -Algorithm SHA256).Hash.ToLowerInvariant())
 Write-Host 'LAYOUT_NATIVE_REOPEN_VBA_AND_DISPLAY_PASS'
}finally{
 if($wb){try{$wb.Close($false)}catch{}}
 if($xl){if($null -ne $security){try{$xl.AutomationSecurity=$security}catch{}};try{$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
 if(-not $success -and (Test-Path -LiteralPath $dst)){Remove-Item -LiteralPath $dst -Force}
}
