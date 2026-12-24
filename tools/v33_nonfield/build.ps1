param([string]$Original,[string]$Workbook)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
$doc=Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $PSScriptRoot 'data.json')|ConvertFrom-Json -AsHashtable
if((Get-FileHash -LiteralPath $Original).Hash -ine 'c352b9e104c201786197498ec4f29e763591eae31e2e71799f7fa7961111fa52'){throw 'unexpected baseline'}
Copy-Item -LiteralPath $Original -Destination $Workbook -Force
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try{
 $wb=$xl.Workbooks.Open($Workbook,0,$false)
 $s=$wb.Worksheets.Item('설정')
 $null=$s.Rows.Item(12).Insert()
 $s.Range('A11:B11').Copy($s.Range('A12:B12'))
 $s.Range('E13:G13').Copy($s.Range('E12:G12'))
 SetText $s 'A12' '비현업 초근계산'
 SetText $s 'B12' '아니오'
 SetText $s 'E13' '비현업 초근계산'
 SetText $s 'F13' '아니오'
 SetText $s 'G13' '예'
 $s.Rows.Item(12).RowHeight=$s.Rows.Item(11).RowHeight
 $f=[string]$s.Range('B13').Formula2
 if($f -notmatch 'B16=V33GeneratedYear'){throw "setting formula not shifted $f"}
 $s.Range('B13').Formula2=$f.Replace('OR(B6="예",B6="아니오"))','OR(B6="예",B6="아니오"),OR(B12="예",B12="아니오"))')
 foreach($a in $doc.guide.Keys){SetText $s $a $doc.guide[$a]}
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  foreach($c in 'F','G','H'){$sh.Range("${c}2:${c}$last").Formula2=[string]$doc.formulas["$m"][$c]}
 }
 foreach($n in 'ThisWorkbook','Module1','V33CompactLayout','V33Hardening'){
  $name=if($n -eq 'ThisWorkbook'){$wb.CodeName}else{$n}
  $module=$wb.VBProject.VBComponents.Item($name).CodeModule
  $module.DeleteLines(1,$module.CountOfLines)
  $source=[IO.File]::ReadAllText((Join-Path $PSScriptRoot "$n.bas"),[Text.Encoding]::UTF8)
  $module.AddFromString($source)
  Write-Host "VBA $name $($module.CountOfLines)"
 }
 $xl.CalculateFullRebuild()
 # Use Excel AutoFit with a narrower unmerged text probe and retain the existing guide styles.
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 foreach($r in 17..55){
  $req=0.0
  foreach($c in 'E','F','G','H','I','J','K'){
   $cell=$s.Range("$c$r");if($cell.MergeArea.Cells.Item(1,1).Address() -ne $cell.Address()){continue}
   if([string]$cell.Text -ne ''){$req=[Math]::Max($req,(MeasureText $scratch $cell))}
  }
  if($req -gt 0){$s.Rows.Item($r).RowHeight=[double][Math]::Max(22.0,[Math]::Ceiling($req+6))}
 }
 foreach($a in @((1..16|ForEach-Object{"A$_";"B$_"})+(1..13|ForEach-Object{"E$_";"F$_";"G$_"})+@('H1','H2','H4','H6','H8','H10','E14','E15','E16'))){
  $cell=$s.Range($a);$req=MeasureText $scratch $cell
  if($req -gt $cell.MergeArea.Height+0.1){throw "clipped $a required=$req available=$($cell.MergeArea.Height)"}
 }
 foreach($r in 17..55){foreach($c in 'E','F','G','H','I','J','K'){
  $cell=$s.Range("$c$r");if($cell.MergeArea.Cells.Item(1,1).Address() -ne $cell.Address() -or [string]$cell.Text -eq ''){continue}
  $req=MeasureText $scratch $cell;if($req -gt $cell.MergeArea.Height+0.1){throw "clipped $c$r"}
 }}
 Write-Host 'GUIDE_FIT_PASS all visible guide and settings cells measured natively'
 $probe.Close($false);$probe=$null
 $wb.Activate();$s.Activate();$s.Range('B1').Select();$xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
 $xl.CutCopyMode=0
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "BUILT $((Get-FileHash -LiteralPath $Workbook).Hash)"
}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
