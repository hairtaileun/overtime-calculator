param([Parameter(Mandatory)][string]$Original,[Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
if((Get-FileHash -LiteralPath $Original).Hash -ine '8692a7d2318e71c37ff770da9121dad62139cc94099df853d442e8a727447ca8'){throw 'unexpected baseline'}
Copy-Item -LiteralPath $Original -Destination $Workbook -Force
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try {
 $wb=$xl.Workbooks.Open($Workbook,0,$false)
 $s=$wb.Worksheets.Item('설정')
 if($s.Range('A12').Value2 -cne '비현업 초근계산' -or $s.Range('B12').Value2 -cne '아니오' -or $s.Range('F13').Value2 -cne '아니오' -or $s.Range('G13').Value2 -cne '예'){throw 'unexpected prior mode'}
 foreach($entry in @(@('A12','현업 초근계산'),@('B12','예'),@('E13','현업 초근계산'),@('F13','예'),@('G13','아니오'),@('F22','B8은 분기 최대 초근시간, B9는 분기 최대 급량 개수. B10(급량), B11(초근)이 각각 예일 때 해당 상한을 적용합니다. B12는 현업 계산 여부입니다.'),@('E31','평일 초근: 현업(B12 예)은 08:01~08:59 출근도 근무시간에 포함하고 정규 9시간과 제외시간을 뺍니다. 비현업(아니오)은 오전 1시간 이상이면 오후도 합산, 오전 미달이면 오후 1시간 이상만 계산한 후 제외시간을 뺍니다. 일일상한은 마지막에 적용합니다.'))){SetText $s $entry[0] $entry[1]}
 $old='설정!$B$12="예"';$new='설정!$B$12="아니오"'
 $formulas=0
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  foreach($r in 2..$last){
   $c=$sh.Range("F$r");$f=[string]$c.Formula2
   if([regex]::Matches($f,[regex]::Escape($old)).Count -ne 2 -or $f.Contains($new)){throw "unexpected formula $m F$r"}
   $c.Formula2=$f.Replace($old,$new);$formulas++
  }
 }
 if($formulas -ne 366){throw "unexpected formula count $formulas"}
 $module=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $vold='설정!$B$12=""예""';$vnew='설정!$B$12=""아니오""';$matches=0
 foreach($n in 1..$module.CountOfLines){
  $line=[string]$module.Lines($n,1)
  if($line.Contains($vnew)){throw "unexpected prior VBA mode at $n"}
  if($line.Contains($vold)){
   $matches+=[regex]::Matches($line,[regex]::Escape($vold)).Count
   $module.ReplaceLine($n,$line.Replace($vold,$vnew))
  }
 }
 if($matches -ne 24){throw "unexpected regeneration branch count $matches"}
 $xl.CalculateFullRebuild()
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 foreach($a in 'A12','B12','E13','F13','G13','F22','E31'){
  $cell=$s.Range($a);$req=MeasureText $scratch $cell
  if($req -gt $cell.MergeArea.Height+0.1){
   if($a -in 'F22','E31' -and $cell.MergeArea.Rows.Count -eq 1){$cell.EntireRow.RowHeight=[Math]::Ceiling($req+6)}
   else{throw "clipped $a required=$req available=$($cell.MergeArea.Height)"}
  }
  if($req -gt $cell.MergeArea.Height+0.1){throw "clipped after adjustment $a"}
  Write-Host "FIT $a required=$req available=$($cell.MergeArea.Height)"
 }
 Write-Host "GUIDE_FIT_PASS $formulas daily formulas and $matches VBA branches"
 $probe.Close($false);$probe=$null
 $wb.Activate();$s.Activate();$s.Range('B1').Select();$xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "BUILT $((Get-FileHash -LiteralPath $Workbook).Hash)"
}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
