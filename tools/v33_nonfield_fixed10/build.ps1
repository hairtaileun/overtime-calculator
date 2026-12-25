param([Parameter(Mandatory)][string]$Original,[Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
if((Get-FileHash -LiteralPath $Original).Hash -ine '3a277cae309ba6ede67d29a642090968e8c49fb73f48a272ec40e01706098b10'){throw 'unexpected baseline'}
Copy-Item -LiteralPath $Original -Destination $Workbook -Force
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try {
 $wb=$xl.Workbooks.Open($Workbook,0,$false);$s=$wb.Worksheets.Item('설정');$led=$wb.Worksheets.Item('급량')
 if($s.Range('A12').Value2 -cne '현업 초근계산' -or $s.Range('B12').Value2 -cne '예'){throw 'unexpected prior baseline'}

 # 1. Update 1~12월 F{last+1} and Module1.V33RestoreMonth for non-field 10h fixed allowance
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

 # 2. Bug B2 & B3(error-safety): patch V33Hardening (Case 12 in V33ExactValidation + IsError guard in V33RefreshVendorOptions)
 $hard=$wb.VBProject.VBComponents.Item('V33Hardening').CodeModule
 $hSrc=[string]$hard.Lines(1,$hard.CountOfLines)
 $oldCase11='            Case 11: f = "예,아니오": blank = False'
 $newCase11="            Case 11: f = ""예,아니오"": blank = False`r`n            Case 12: f = ""예,아니오"": blank = False"
 if(([regex]::Matches($hSrc,[regex]::Escape($oldCase11))).Count -ne 1){throw 'unexpected V33ExactValidation Case 11'}
 $hSrc=$hSrc.Replace($oldCase11,$newCase11)
 $oldSame=(@'
    same = (old = n + 1 And CStr(sh.Range("AA1").Value2) = "사용처 선택 목록(자동)")
    If same Then
        For i = 1 To n
            If StrComp(CStr(sh.Cells(i + 1, 27).Value2), CStr(items(i, 1)), vbBinaryCompare) <> 0 Then same = False: Exit For
        Next i
    End If
'@ -replace "\r?\n","`r`n")
 $newSame=(@'
    same = (old = n + 1)
    If same Then
        If IsError(sh.Range("AA1").Value2) Then
            same = False
        ElseIf CStr(sh.Range("AA1").Value2) <> "사용처 선택 목록(자동)" Then
            same = False
        End If
    End If
    If same Then
        For i = 1 To n
            If IsError(sh.Cells(i + 1, 27).Value2) Then
                same = False: Exit For
            ElseIf StrComp(CStr(sh.Cells(i + 1, 27).Value2), CStr(items(i, 1)), vbBinaryCompare) <> 0 Then
                same = False: Exit For
            End If
        Next i
    End If
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($hSrc,[regex]::Escape($oldSame))).Count -ne 1){throw 'unexpected V33RefreshVendorOptions same block'}
 $hSrc=$hSrc.Replace($oldSame,$newSame)
 $hard.DeleteLines(1,$hard.CountOfLines);$hard.AddFromString($hSrc)

 # 3. Bug B1, B3, B4: patch ThisWorkbook (급량 O:P reject, 급량 AA guard, 설정 B13:B16 restore)
 $thisWb=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $wSrc=[string]$thisWb.Lines(1,$thisWb.CountOfLines)

 $oldCfgBlock=(@'
    If sh.name = "설정" Then
        Set hit = Application.Intersect(Target, sh.Range("B1:B12,B16"))
        If hit Is Nothing Then Exit Sub
        If IsEmpty(v33CfgState) Then V33CaptureSettings
        Application.EnableEvents = False
        If Not Application.Intersect(hit, sh.Range("B16")) Is Nothing Then
            If IsError(sh.Range("B16").Formula) Then
                sh.Range("B16").Formula = "=V33GeneratedYear"
            ElseIf CStr(sh.Range("B16").Formula) <> "=V33GeneratedYear" Then
                sh.Range("B16").Formula = "=V33GeneratedYear"
            End If
        End If
'@ -replace "\r?\n","`r`n")
 $newCfgBlock=(@'
    If sh.name = "설정" Then
        Set hit = Application.Intersect(Target, sh.Range("B1:B16"))
        If hit Is Nothing Then Exit Sub
        If IsEmpty(v33CfgState) Then V33CaptureSettings
        Application.EnableEvents = False
        V33RestoreSettingsStatus sh, hit
        Set area = Application.Intersect(hit, sh.Range("B1:B12"))
        If area Is Nothing Then
            Application.EnableEvents = prior
            Exit Sub
        End If
        Set hit = area
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($wSrc,[regex]::Escape($oldCfgBlock))).Count -ne 1){throw 'unexpected settings change block'}
 $wSrc=$wSrc.Replace($oldCfgBlock,$newCfgBlock)

 $oldLedgerBlock=(@'
    ElseIf sh.name = "급량" Then
        Set hit = Application.Intersect(Target, sh.Range("A2:Q1048576"))
        If hit Is Nothing Then Exit Sub
        Application.EnableEvents = False
        If Not V33FastLedger(sh, hit) Then V33UpdateVendors sh, hit
'@ -replace "\r?\n","`r`n")
 $newLedgerBlock=(@'
    ElseIf sh.name = "급량" Then
        If Not Application.Intersect(Target, sh.Range("AA:AA")) Is Nothing Then
            Application.EnableEvents = False
            V33RefreshVendorOptions sh
            Application.EnableEvents = prior
        End If
        Set hit = Application.Intersect(Target, sh.Range("A2:Q1048576"))
        If hit Is Nothing Then Exit Sub
        Application.EnableEvents = False
        If Not V33FastLedger(sh, hit) Then V33UpdateVendors sh, hit
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($wSrc,[regex]::Escape($oldLedgerBlock))).Count -ne 1){throw 'unexpected ledger change block'}
 $wSrc=$wSrc.Replace($oldLedgerBlock,$newLedgerBlock)

 $oldVendorsAnchor=(@'
    nr = V33LedgerLast(sh)
    If nr < v33LedgerRows Then GoTo Reject
    If nr > 10000 Then GoTo Reject
'@ -replace "\r?\n","`r`n")
 $newVendorsAnchor=(@'
    nr = V33LedgerLast(sh)
    If nr < v33LedgerRows Then GoTo Reject
    If nr > 10000 Then GoTo Reject
    If Not Application.Intersect(hit, sh.Range("O:P")) Is Nothing Then GoTo Reject
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($wSrc,[regex]::Escape($oldVendorsAnchor))).Count -ne 1){throw 'unexpected V33UpdateVendors anchor'}
 $wSrc=$wSrc.Replace($oldVendorsAnchor,$newVendorsAnchor)

 $statusHelper=(@'

Private Sub V33EnsureCellFormula(ByVal c As Range, ByVal f As String)
    If IsError(c.Formula) Then
        c.Formula = f
    ElseIf CStr(c.Formula) <> f Then
        c.Formula = f
    End If
End Sub

Private Sub V33RestoreSettingsStatus(ByVal sh As Worksheet, ByVal hit As Range)
    If Not Application.Intersect(hit, sh.Range("B13")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B13"), "=IFERROR(IF(AND(COUNT(B1,B2,B4,B5,B16)=5,B16=V33GeneratedYear,B1=INT(B1),B1>=1901,B1<=9998,B2>=0,B2<=24,B2=INT(B2),B4>=0,B4<B5,B5<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001,OR(B6=""예"",B6=""아니오""),OR(B12=""예"",B12=""아니오"")),""정상"",""설정 오류""),""설정 오류"")"
    End If
    If Not Application.Intersect(hit, sh.Range("B14")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B14"), "=IFERROR(IF(AND(COUNT(B7)=1,B7>=0,B7=INT(B7),IF(B10=""아니오"",TRUE,IF(B10=""예"",AND(COUNT(B9)=1,B9>=0,B9=INT(B9)),FALSE))),""정상"",""설정 오류""),""설정 오류"")"
    End If
    If Not Application.Intersect(hit, sh.Range("B15")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B15"), "=IFERROR(IF(AND(COUNT(B3)=1,B3>=0,B3<=744,B3=INT(B3),IF(B11=""아니오"",TRUE,IF(B11=""예"",AND(COUNT(B8)=1,B8>=0,B8<=2208,B8=INT(B8)),FALSE))),""정상"",""설정 오류""),""설정 오류"")"
    End If
    If Not Application.Intersect(hit, sh.Range("B16")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B16"), "=V33GeneratedYear"
    End If
End Sub
'@ -replace "\r?\n","`r`n")
 $wSrc=$wSrc+$statusHelper
 $thisWb.DeleteLines(1,$thisWb.CountOfLines);$thisWb.AddFromString($wSrc)

 # Hide 급량!AA helper column (Bug B3)
 $led.Columns.Item('AA').Hidden=$true

 # 4. Update in-sheet manual (E31, E41)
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
