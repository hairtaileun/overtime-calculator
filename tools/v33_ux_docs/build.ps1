param([Parameter(Mandatory)][string]$Original,[Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
if((Get-FileHash -LiteralPath $Original).Hash -ine '6153cd96b937f8465fe91c3d893dacfc71fe3aca45ad1002c075ffaa2c66c0b5'){throw 'unexpected baseline'}
Copy-Item -LiteralPath $Original -Destination $Workbook -Force
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try {
 $wb=$xl.Workbooks.Open($Workbook,0,$false);$s=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량')

 # 1. UX #1: Flush pending quarter summary format when activating a quarter sheet (3/6/9/12월)
 $thisWb=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $wSrc=[string]$thisWb.Lines(1,$thisWb.CountOfLines)
 $oldAct=(@'
Private Sub Workbook_SheetActivate(ByVal sh As Object)
    Dim m As Long, y As Long, r As Long, verified As Boolean
    m = V33FixedMonth(sh)
    If m = 0 Then Exit Sub
'@ -replace "\r?\n","`r`n")
 $newAct=(@'
Private Sub Workbook_SheetActivate(ByVal sh As Object)
    Dim m As Long, y As Long, r As Long, verified As Boolean
    m = V33FixedMonth(sh)
    If m = 0 Then Exit Sub
    If v33SummaryPending And (m Mod 3 = 0) Then V33FlushPending True
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($wSrc,[regex]::Escape($oldAct))).Count -ne 1){throw 'unexpected Workbook_SheetActivate block'}
 $wSrc=$wSrc.Replace($oldAct,$newAct)
 $thisWb.DeleteLines(1,$thisWb.CountOfLines);$thisWb.AddFromString($wSrc)

 # 2. UX #5: Add integer check to 급량!P2:P30 and Module1.V33SetLedgerFormula
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $mSrc=[string]$mod.Lines(1,$mod.CountOfLines)
 $oldPLine='    sh.Cells(r, 16).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(COUNT(O" & r & ")<>1,O" & r & ",IF(OR(COUNTA(B" & r & ":N" & r & ")<>COUNT(B" & r & ":N" & r & "),MIN(B" & r & ":N" & r & ")<0),""금액 오류"",SUM(B" & r & ":N" & r & ")-O" & r & "))),""금액 오류"")"'
 $newPLine='    sh.Cells(r, 16).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(COUNT(O" & r & ")<>1,O" & r & ",IF(OR(COUNTA(B" & r & ":N" & r & ")<>COUNT(B" & r & ":N" & r & "),MIN(B" & r & ":N" & r & ")<0,SUMPRODUCT(--(B" & r & ":N" & r & "<>""""),--(INT(IFERROR(B" & r & ":N" & r & "*1,0))<>IFERROR(B" & r & ":N" & r & "*1,0)))>0),""금액 오류"",SUM(B" & r & ":N" & r & ")-O" & r & "))),""금액 오류"")"'
 if(([regex]::Matches($mSrc,[regex]::Escape($oldPLine))).Count -ne 1){throw 'unexpected V33SetLedgerFormula P line'}
 $mSrc=$mSrc.Replace($oldPLine,$newPLine)
 $mod.DeleteLines(1,$mod.CountOfLines);$mod.AddFromString($mSrc)
 for($r=2;$r -le 30;$r++){
  $led.Cells.Item($r,16).Formula2="=IFERROR(IF(A$r="""",IF(COUNTA(B${r}:N$r,Q$r)>0,""사용처 누락"",""""),IF(COUNT(O$r)<>1,O$r,IF(OR(COUNTA(B${r}:N$r)<>COUNT(B${r}:N$r),MIN(B${r}:N$r)<0,SUMPRODUCT(--(B${r}:N$r<>""""),--(INT(IFERROR(B${r}:N$r*1,0))<>IFERROR(B${r}:N$r*1,0)))>0),""금액 오류"",SUM(B${r}:N$r)-O$r))),""금액 오류"")"
 }

 # 3. UX #3 & #2: Normalize F{last+2}:F{last+3} to [h]:mm and set clean print FitToPagesWide=1
 $s.PageSetup.Zoom=$false;$s.PageSetup.FitToPagesWide=1;$s.PageSetup.FitToPagesTall=$false
 $led.PageSetup.Orientation=2;$led.PageSetup.Zoom=$false;$led.PageSetup.FitToPagesWide=1;$led.PageSetup.FitToPagesTall=$false
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  $sh.Range("F$($last+2):F$($last+3)").NumberFormat='[h]:mm'
  $sh.PageSetup.Orientation=2;$sh.PageSetup.Zoom=$false;$sh.PageSetup.FitToPagesWide=1;$sh.PageSetup.FitToPagesTall=1
 }

 # 4. UX #4: Remove leftover hidden _FilterDatabase name (Excel manages internal _xlpm.* names)
 $toDelete=@()
 foreach($nm in $wb.Names){
  if($nm.Name -like '*_FilterDatabase'){
   $toDelete+=$nm
  }
 }
 foreach($nm in $toDelete){
  Write-Host "DELETE_LEGACY_NAME $($nm.Name)"
  $nm.Delete()
 }

 # 5. Update in-sheet user guide cells on 설정 sheet
 $guideUpdates=@(
  @('H4','2. 현업 F2:F13 또는 비현업 G2:G13을 복사해 B1에 Ctrl+V로 붙여넣으세요(연도 유지 시 F3:F13·G3:G13 → B2).'),
  @('E22','분기상한·현업 (B8:B12)'),
  @('F22','B8 분기 초근상한, B9 분기 급량상한(B10·B11 예일 때 적용, 기관·부서 자체 관리용). B12 예는 현업, 아니오는 비현업(월 기본 정액분 10시간 포함)입니다.'),
  @('F25','실제 시각을 06:00, 20:00처럼 00:00~23:59 분 단위로 입력합니다. 자정(24:00) 이후 익일 퇴근 근무는 지원하지 않습니다.'),
  @('F26','기본값은 평일 01:00, 휴일 00:00. 추가 공제가 있으면 Delete로 비우지 말고 총 제외시간을 바로 덮어쓰세요(Delete 시 이전 값 복원). 평일 기본 1시간+추가 30분은 01:30, 00:30만 쓰면 총 30분만 공제합니다. 평일/휴일 변경 또는 재생성 시 기본값으로 돌아갑니다.'),
  @('E33','휴일근무수당 예: 09:00~18:00 전체 근무 기준이며 늦은 출근·이른 퇴근 입력값은 09:00·18:00으로 보정·경고하고 출퇴근 모두 입력 시 휴근 1일(초근·급량 0)로 집계합니다. 아니오: 휴일 초근·급량을 계산하며 비현업은 공제 후 1시간 미만 초근 제외, 공제 후 1시간 이상이면 급량 1개입니다.'),
  @('E41','하단 인정초근은 일일초과의 합계이며, 비현업(B12 아니오)일 때는 월 15일 이상 출근 전제로 기본 정액분 10:00을 자동 합산합니다(15일 미만·휴직 월은 별도 확인). 우측 월상한시간은 인정 가능 시간, 월인정시간은 최종 인정시간입니다.')
 )
 foreach($entry in $guideUpdates){SetText $s $entry[0] $entry[1]}
 $xl.CalculateFullRebuild()

 # Verify text fit on ALL 161 non-empty cells in 설정!A1:K55, auto-expanding single-row cells if needed
 $probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 foreach($entry in $guideUpdates){
  $a=$entry[0];$cell=$s.Range($a);$req=MeasureText $scratch $cell
  if($req -gt $cell.MergeArea.Height+0.1){
   if($cell.MergeArea.Rows.Count -eq 1){$cell.EntireRow.RowHeight=[Math]::Ceiling($req+6)}
   else{throw "clipped multi-row merge $a required=$req available=$($cell.MergeArea.Height)"}
  }
  if($req -gt $cell.MergeArea.Height+0.1){throw "guide text clipped $a required=$req available=$($cell.MergeArea.Height)"}
  Write-Host "GUIDE_FIT $a required=$req available=$($cell.MergeArea.Height)"
 }
 $probe.Close($false);$probe=$null
 $wb.Activate();$s.Activate();$s.Range('B1').Select();$xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "BUILT $((Get-FileHash -LiteralPath $Workbook).Hash) SIZE $((Get-Item -LiteralPath $Workbook).Length)"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
