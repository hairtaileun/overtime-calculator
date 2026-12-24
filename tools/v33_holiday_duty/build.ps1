param([Parameter(Mandatory)][string]$Original,[Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
if((Get-FileHash -LiteralPath $Original).Hash -ine 'cfcef441958f84a213f842525f59eaa5605d46879c5c13fbbc40ae05278ba8c1'){throw 'unexpected baseline'}
Copy-Item -LiteralPath $Original -Destination $Workbook -Force
$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try {
 $wb=$xl.Workbooks.Open($Workbook,0,$false);$s=$wb.Worksheets.Item('설정')
 if($s.Range('B6').Value2 -cne '예' -or $s.Range('A12').Value2 -cne '현업 초근계산'){throw 'unexpected prior baseline'}
 $patch=Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot 'formulas.json')|ConvertFrom-Json
 $module=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 foreach($item in $patch){
  $sh=$wb.Worksheets.Item("$($item.month)월");$c=$sh.Range($item.addr)
  if([string]$c.Formula2 -cne $item.old){throw "unexpected formula $($item.month) $($item.addr)"}
  $c.Formula2=[string]$item.new
  $hits=@(1..$module.CountOfLines|Where-Object{([string]$module.Lines($_,1)).Trim() -ceq $item.old_lines[0]})
  if($hits.Count -ne 1){throw "unexpected source match $($item.month) count=$($hits.Count)"}
  $i=$hits[0];if(([string]$module.Lines($i+1,1)).Trim() -cne $item.old_lines[1]){throw 'unexpected continuation'}
  $module.DeleteLines($i,2);$module.InsertLines($i,[string]$item.new_line)
 }
 $m=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $source=[string]$m.Lines(1,$m.CountOfLines)
 $anchor='        V33CaptureMonthInputs sh, hit'
 if(([regex]::Matches($source,[regex]::Escape($anchor))).Count -ne 1){throw 'unexpected event source'}
 $block=@'
        ' Normalize only explicitly edited time cells after the whole edit passed validation.
        If V33Text(Me.Worksheets("설정").Range("B6").Value2) = "예" Then
            For Each c In hit.Cells
                If c.Column = 3 Or c.Column = 4 Then
                    If V33Text(sh.Cells(c.Row, 2).Value2) = "휴일" And V33Minute(c.Value2) Then
                        If c.Column = 3 Then
                            If Round(CDbl(c.Value2) * 1440, 0) > 540 Then
                                c.Value2 = CDbl(TimeSerial(9, 0, 0))
                                corrected = corrected + 1
                                If corrected <= 6 Then correctedCells = correctedCells & " " & c.Address(False, False)
                            End If
                        Else
                            If Round(CDbl(c.Value2) * 1440, 0) < 1080 Then
                                c.Value2 = CDbl(TimeSerial(18, 0, 0))
                                corrected = corrected + 1
                                If corrected <= 6 Then correctedCells = correctedCells & " " & c.Address(False, False)
                            End If
                        End If
                    End If
                End If
            Next c
        End If
'@
 $source=$source.Replace($anchor,$block+"`r`n"+$anchor)
 $dim='Dim prior As Boolean, n As Long, msg As String, old As Variant, checked As Object, switchesChanged As Boolean'
 if(([regex]::Matches($source,[regex]::Escape($dim))).Count -ne 1){throw 'unexpected event declarations'}
 $source=$source.Replace($dim,$dim+', corrected As Long, correctedCells As String')
 $end="    Application.EnableEvents = prior`r`n    Exit Sub`r`nRejectMonth:"
 if(-not $source.Contains($end)){throw 'unexpected event end'}
 $warning=@'
    Application.EnableEvents = prior
    If corrected > 0 And Application.Visible Then
        MsgBox "휴일근무수당은 09:00~18:00 전체 근무가 필요합니다. 해당 입력값을 09:00 또는 18:00으로 보정했습니다. 실제 근무가 부족한 날은 지급 대상이 아닙니다." & vbCrLf & "보정: " & sh.name & correctedCells & " (" & corrected & "개 셀)", vbExclamation + vbOKOnly, "휴일근무시간 확인"
    End If
    Exit Sub
RejectMonth:
'@
 $source=$source.Replace($end,$warning)
 $m.DeleteLines(1,$m.CountOfLines);$m.AddFromString($source)
 SetText $s 'E33' '휴일근무수당 예: 09:00~18:00 전체 근무가 필요하며 늦은 출근·이른 퇴근 입력값은 각각 09:00·18:00으로 보정하고 경고합니다. 출퇴근 모두 입력 시 휴근 1일, 초근·급량은 0. 아니오: 휴일 초근·급량을 계산하며 공제 후 1시간 이상이면 급량 1개입니다.'
 $xl.CalculateFullRebuild();$probe=$xl.Workbooks.Add();$scratch=$probe.Worksheets.Item(1)
 $cell=$s.Range('E33');$req=MeasureText $scratch $cell
 if($req -gt $cell.MergeArea.Height+0.1){
  if($cell.MergeArea.Rows.Count -ne 1){throw 'unexpected guide merge'}
  $cell.EntireRow.RowHeight=[Math]::Ceiling($req+6)
 }
 if($req -gt $cell.MergeArea.Height+0.1){throw 'guide text clipped'}
 Write-Host "GUIDE_FIT_PASS E33 required=$req available=$($cell.MergeArea.Height); duty-formulas=$($patch.Count)"
 $probe.Close($false);$probe=$null
 $wb.Activate();$s.Activate();$s.Range('B1').Select();$xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
 $wb.Save();$wb.Close($false);$wb=$null
 Write-Host "BUILT $((Get-FileHash -LiteralPath $Workbook).Hash)"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
