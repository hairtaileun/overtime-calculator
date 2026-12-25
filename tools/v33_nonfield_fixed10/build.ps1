param([Parameter(Mandatory)][string]$Original,[Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
if((Get-FileHash -LiteralPath $Original).Hash -ine '3a277cae309ba6ede67d29a642090968e8c49fb73f48a272ec40e01706098b10'){throw 'unexpected baseline'}
Copy-Item -LiteralPath $Original -Destination $Workbook -Force
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try {
 $wb=$xl.Workbooks.Open($Workbook,0,$false);$s=$wb.Worksheets.Item('설정')
 if($s.Range('A12').Value2 -cne '현업 초근계산' -or $s.Range('B12').Value2 -cne '예'){throw 'unexpected prior baseline'}
 $module=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $updatedSheets=0;$updatedVba=0
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  $sum=$last+1
  $addr="F$sum"
  $oldF="=SUM(F2:F$last)"
  $newF="=SUM(F2:F$last)+IF(AND(설정!`$B`$13=""정상"",설정!`$B`$12=""아니오""),TIME(10,0,0),0)"
  $c=$sh.Range($addr)
  if([string]$c.Formula2 -cne $oldF){throw "unexpected formula ${m}월!$addr actual=$($c.Formula2)"}
  $c.Formula2=$newF
  $updatedSheets++
  $oldVba="V33EnsureFormula sh.Range(""$addr""), ""=SUM(F2:F$last)"""
  $newVba="V33EnsureFormula sh.Range(""$addr""), ""=SUM(F2:F$last)+IF(AND(설정!`$B`$13=""""정상"""",설정!`$B`$12=""""아니오""""),TIME(10,0,0),0)"""
  $hits=@(1..$module.CountOfLines|Where-Object{([string]$module.Lines($_,1)).Trim() -ceq $oldVba})
  if($hits.Count -lt 1){throw "missing VBA line for ${m}월!$addr"}
  # Match the exact Case m block in V33RestoreMonth
  $caseLine=@(1..$module.CountOfLines|Where-Object{([string]$module.Lines($_,1)).Trim() -ceq "Case $m"})
  if($caseLine.Count -ne 1){throw "unexpected Case $m count=$($caseLine.Count)"}
  $targetLine=$null
  for($i=$caseLine[0]+1;$i -le $module.CountOfLines;$i++){
   $t=([string]$module.Lines($i,1)).Trim()
   if($t -like 'Case *' -or $t -eq 'End Select'){break}
   if($t -ceq $oldVba){$targetLine=$i;break}
  }
  if($null -eq $targetLine){throw "missing VBA line in Case $m for $addr"}
  $origRaw=[string]$module.Lines($targetLine,1)
  $indent=$origRaw.Substring(0,$origRaw.Length - $origRaw.TrimStart().Length)
  $module.ReplaceLine($targetLine,$indent+$newVba)
  $updatedVba++
 }
 if($updatedSheets -ne 12 -or $updatedVba -ne 12){throw "unexpected update counts sheets=$updatedSheets vba=$updatedVba"}
 $e31='평일 초근: 현업(B12 예)은 08:01~08:59 출근도 근무시간에 포함하고 정규 9시간과 제외시간을 뺍니다. 비현업(아니오)은 오전 1시간 이상이면 오후도 합산, 오전 미달이면 오후 1시간 이상만 계산한 후 제외시간을 빼며 월 인정초근에 기본 정액분 10시간을 더합니다. 일일상한은 마지막에 적용합니다.'
 $e41='하단 인정초근은 일일초과의 합계이며, 비현업(B12 아니오)일 때는 기본 정액분 10:00을 자동 합산합니다. 우측 월상한시간은 해당 월에 인정 가능한 시간, 월인정시간은 월·분기상한 적용 후 최종 인정시간입니다.'
 SetText $s 'E31' $e31
 SetText $s 'E41' $e41
 $xl.CalculateFullRebuild()
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 foreach($a in 'E31','E41'){
  $cell=$s.Range($a);$req=MeasureText $scratch $cell
  if($req -gt $cell.MergeArea.Height+0.1){
   if($cell.MergeArea.Rows.Count -ne 1){throw "unexpected guide merge $a"}
   $cell.EntireRow.RowHeight=[Math]::Ceiling($req+6)
  }
  if($req -gt $cell.MergeArea.Height+0.1){throw "guide text clipped $a"}
  Write-Host "GUIDE_FIT $a required=$req available=$($cell.MergeArea.Height)"
 }
 $probe.Close($false);$probe=$null
 $wb.Activate();$s.Activate();$s.Range('B1').Select();$xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "BUILT $((Get-FileHash -LiteralPath $Workbook).Hash) SIZE $((Get-Item -LiteralPath $Workbook).Length)"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
