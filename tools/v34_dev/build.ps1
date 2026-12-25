param([Parameter(Mandatory)][string]$Original,[Parameter(Mandatory)][string]$Workbook)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'guide_common.ps1')
if((Get-FileHash -LiteralPath $Original).Hash -ine '0a9e824e96e67c79cd49b692c45a430a04189e09c4d4f64b52a114dbff36dc5a'){throw 'unexpected v3.3 baseline'}
Copy-Item -LiteralPath $Original -Destination $Workbook -Force

function Build-F-Formula([int]$m){
 $a='INDEX($A:$A,ROW())';$b='INDEX($B:$B,ROW())';$c='INDEX($C:$C,ROW())';$d='INDEX($D:$D,ROW())';$e='INDEX($E:$E,ROW())'
 $ex="IF($e="""",0,$e)"
 $bad="OR($a="""",COUNT($a)<>1,$a<>INT($a),YEAR($a)<>V33GeneratedYear,MONTH($a)<>$m,AND($b<>""평일"",$b<>""휴일""),AND($c<>"""",OR(COUNT($c)<>1,$c<0,$c>=1,ABS($c*1440-ROUND($c*1440,0))>=0.0000001)),AND($d<>"""",OR(COUNT($d)<>1,$d<0,$d>=1,ABS($d*1440-ROUND($d*1440,0))>=0.0000001)),AND($c<>"""",$d<>"""",$d<=$c),AND($e<>"""",OR(COUNT($e)<>1,$e<0,$e>=1,ABS($e*1440-ROUND($e*1440,0))>=0.0000001)))"
 $holNet="ROUND((MIN($d,설정!`$B`$5)-MAX($c,설정!`$B`$4)-$ex)*1440,0)"
 $hol="IF(설정!`$B`$6=""아니오"",MIN(설정!`$B`$2*60,MAX(0,IF(AND(설정!`$B`$12=""아니오"",$holNet<60),0,$holNet)))/1440,0)"
 $am="MAX(0,ROUND((MIN($d,설정!`$B`$5,TIME(9,0,0))-MAX($c,설정!`$B`$4))*1440,0))"
 $pm="MAX(0,ROUND((MIN($d,설정!`$B`$5)-MAX($c,설정!`$B`$4,TIME(18,0,0)))*1440,0))"
 $nonField="MAX(0,IF($am>=60,$am+$pm,IF($pm>=60,$pm,0))-60-ROUND($ex*1440,0))"
 $field="MAX(0,ROUND((MIN($d,설정!`$B`$5)-MAX($c,설정!`$B`$4)-$ex)*1440,0)-600)"
 $wk="MIN(설정!`$B`$2*60,IF(설정!`$B`$12=""아니오"",$nonField,$field))/1440"
 return "=IFERROR(IF(OR($bad,$c="""",$d="""",설정!`$B`$13<>""정상""),0,IF($b=""휴일"",$hol,$wk)),0)"
}
function Build-G-Formula([int]$m){
 $a='INDEX($A:$A,ROW())';$b='INDEX($B:$B,ROW())';$c='INDEX($C:$C,ROW())';$d='INDEX($D:$D,ROW())';$e='INDEX($E:$E,ROW())'
 $ex="IF($e="""",0,$e)"
 $bad="OR($a="""",COUNT($a)<>1,$a<>INT($a),YEAR($a)<>V33GeneratedYear,MONTH($a)<>$m,AND($b<>""평일"",$b<>""휴일""),AND($c<>"""",OR(COUNT($c)<>1,$c<0,$c>=1,ABS($c*1440-ROUND($c*1440,0))>=0.0000001)),AND($d<>"""",OR(COUNT($d)<>1,$d<0,$d>=1,ABS($d*1440-ROUND($d*1440,0))>=0.0000001)),AND($c<>"""",$d<>"""",$d<=$c),AND($e<>"""",OR(COUNT($e)<>1,$e<0,$e>=1,ABS($e*1440-ROUND($e*1440,0))>=0.0000001)))"
 $holNet="ROUND((MIN($d,설정!`$B`$5)-MAX($c,설정!`$B`$4)-$ex)*1440,0)"
 return "=IFERROR(IF(OR($bad,$a="""",설정!`$B`$13<>""정상""),0,IF($b=""휴일"",IF(AND(설정!`$B`$6=""아니오"",$c<>"""",$d<>"""",$holNet>=60),1,0),IF(AND($c<>"""",$c<=TIME(8,0,0)),1,0))),0)"
}
function Build-H-Formula([int]$m){
 $a='INDEX($A:$A,ROW())';$b='INDEX($B:$B,ROW())';$c='INDEX($C:$C,ROW())';$d='INDEX($D:$D,ROW())';$e='INDEX($E:$E,ROW())'
 $bad="OR($a="""",COUNT($a)<>1,$a<>INT($a),YEAR($a)<>V33GeneratedYear,MONTH($a)<>$m,AND($b<>""평일"",$b<>""휴일""),AND($c<>"""",OR(COUNT($c)<>1,$c<0,$c>=1,ABS($c*1440-ROUND($c*1440,0))>=0.0000001)),AND($d<>"""",OR(COUNT($d)<>1,$d<0,$d>=1,ABS($d*1440-ROUND($d*1440,0))>=0.0000001)),AND($c<>"""",$d<>"""",$d<=$c),AND($e<>"""",OR(COUNT($e)<>1,$e<0,$e>=1,ABS($e*1440-ROUND($e*1440,0))>=0.0000001)))"
 return "=IFERROR(IF(OR($bad,$a="""",설정!`$B`$13<>""정상""),0,IF($b=""평일"",IF(AND($d<>"""",$d>=TIME(19,0,0)),1,0),0)),0)"
}
function Build-Duty-Formula([int]$m){
 $a="V33M${m}A";$b="V33M${m}B";$c="V33M${m}C";$d="V33M${m}D";$e="V33M${m}E"
 $eOk="(($e="""")+(($e<>"""")*IFERROR(($e*1=$e)*($e>=0)*($e<1)*(ABS($e*1440-ROUND($e*1440,0))<0.0000001),0)))"
 return "=IF(설정!`$B`$6<>""예"","""",IF(설정!`$B`$13<>""정상"",""설정 오류"",SUMPRODUCT(IFERROR(($a>0)*($a*1=$a)*(INT($a)=$a)*(YEAR($a)=V33GeneratedYear)*(MONTH($a)=$m)*($b=""휴일"")*($c<>"""")*($c*1=$c)*($c>=0)*($c<1)*(ABS($c*1440-ROUND($c*1440,0))<0.0000001)*($c<=TIME(9,0,0))*($d<>"""")*($d*1=$d)*($d>=TIME(18,0,0))*($d<1)*(ABS($d*1440-ROUND($d*1440,0))<0.0000001)*$eOk,0))))"
}
function Vba-String-Expr([string]$s,[int]$chunk=180){
 $parts=@()
 for($i=0;$i -lt $s.Length;$i+=$chunk){
  $len=[Math]::Min($chunk,$s.Length-$i)
  $parts+='"'+$s.Substring($i,$len).Replace('"','""')+'"'
 }
 return ($parts -join " & _`r`n            ")
}

$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try {
 $wb=$xl.Workbooks.Open($Workbook,0,$false);$s=$wb.Worksheets.Item('설정')

 # 1. Update all 12 monthly sheets: E1='추가제외', E2:E{last} blank, F/G/H/Duty formulas
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  $sh.Range('E1').Value2='추가제외'
  $sh.Range("E2:E$last").ClearContents()|Out-Null
  $sh.Range("F2:F$last").Formula2=(Build-F-Formula $m)
  $sh.Range("G2:G$last").Formula2=(Build-G-Formula $m)
  $sh.Range("H2:H$last").Formula2=(Build-H-Formula $m)
  $sh.Range("F$($last+4)").Formula2=(Build-Duty-Formula $m)
 }

 # 2. Update Module1: V33ApplyReset (clear C2:E{last}, no E formula) + V33RestoreMonth (all 12 months)
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $mSrc=[string]$mod.Lines(1,$mod.CountOfLines)
 $oldClear='        sh.Range("C2:D" & lastRow & ",I2:K" & lastRow).ClearContents'
 $newClear='        sh.Range("C2:E" & lastRow & ",I2:K" & lastRow).ClearContents'
 if(([regex]::Matches($mSrc,[regex]::Escape($oldClear))).Count -ne 1){throw 'unexpected clear line in Module1'}
 $mSrc=$mSrc.Replace($oldClear,$newClear)
 $oldEReset='    sh.Range("E2:E" & lastRow).Formula2R1C1 = "=IF(RC2=""평일"",TIME(1,0,0),0)"'
 $newEReset='    sh.Range("E2:E" & lastRow).ClearContents'
 if(([regex]::Matches($mSrc,[regex]::Escape($oldEReset))).Count -ne 1){throw 'unexpected E reset line in Module1'}
 $mSrc=$mSrc.Replace($oldEReset,$newEReset)

 # Rebuild Module1 lines for F/G/H/Duty inside V33RestoreMonth
 $mod.DeleteLines(1,$mod.CountOfLines);$mod.AddFromString($mSrc)
 foreach($m in 1..12){
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  $dutyAddr="F$($last+4)"
  $caseLine=@(1..$mod.CountOfLines|Where-Object{([string]$mod.Lines($_,1)).Trim() -ceq "Case $m"})
  if($caseLine.Count -ne 1){throw "unexpected Case $m"}
  $start=$caseLine[0]+1
  $end=$mod.CountOfLines
  for($i=$start;$i -le $mod.CountOfLines;$i++){
   $t=([string]$mod.Lines($i,1)).Trim()
   if($t -like 'Case *' -or $t -eq 'End Select'){$end=$i-1;break}
  }
  # Replace F2:F, G2:G, H2:H block (starts at F2:F line, ends before next V33EnsureFormula)
  $fStart=$null;$fEnd=$null;$dLine=$null
  for($i=$start;$i -le $end;$i++){
   $t=([string]$mod.Lines($i,1)).Trim()
   if($null -eq $fStart -and $t -like 'sh.Range("F2:F" & lastRow).Formula2 = *'){$fStart=$i}
   if($null -ne $fStart -and $null -eq $fEnd -and $t -like 'V33EnsureFormula *'){$fEnd=$i-1}
   if($t -like "V33EnsureFormula sh.Range(""$dutyAddr""), *"){$dLine=$i}
  }
  if($null -eq $fStart -or $null -eq $fEnd -or $null -eq $dLine){throw "missing anchors in Case $m"}
  # Replace duty line first (it is below fEnd so indices stay valid!)
  $newDutyCode="            V33EnsureFormula sh.Range(""$dutyAddr""), " + (Vba-String-Expr (Build-Duty-Formula $m) 200)
  $mod.DeleteLines($dLine,1)
  $mod.InsertLines($dLine,$newDutyCode)
  # Now replace F/G/H block
  $newFGH=@(
   ('            sh.Range("F2:F" & lastRow).Formula2 = ' + (Vba-String-Expr (Build-F-Formula $m) 180))
   ('            sh.Range("G2:G" & lastRow).Formula2 = ' + (Vba-String-Expr (Build-G-Formula $m) 180))
   ('            sh.Range("H2:H" & lastRow).Formula2 = ' + (Vba-String-Expr (Build-H-Formula $m) 180))
  ) -join "`r`n"
  $mod.DeleteLines($fStart,($fEnd-$fStart+1))
  $mod.InsertLines($fStart,$newFGH)
 }

 # 3. Update V33Hardening: shorthand-compatible DV formulas, allowBlank=True for E, V33ExactValidation, V33MonthPresentation, V33SettingsPresentation
 $hard=$wb.VBProject.VBComponents.Item('V33Hardening').CodeModule
 $hSrc=[string]$hard.Lines(1,$hard.CountOfLines)
 $oldMonthDV=(@'
    V33DV sh.Range("C2:C" & lastRow), xlValidateCustom, "=IFERROR(OR(C2="""",AND($A2<>"""",COUNT(C2)=1,C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001,OR(D2="""",D2>C2))),FALSE)", "출근시간은 HH:MM이며 퇴근보다 빨라야 합니다."
    V33DV sh.Range("D2:D" & lastRow), xlValidateCustom, "=IFERROR(OR(D2="""",AND($A2<>"""",COUNT(D2)=1,D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001,OR(C2="""",D2>C2))),FALSE)", "퇴근시간은 HH:MM이며 출근보다 늦어야 합니다."
    V33DV sh.Range("E2:E" & lastRow), xlValidateCustom, "=IFERROR(AND($A2<>"""",COUNT(E2)=1,E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),FALSE)", "제외시간은 HH:MM으로 입력하세요.", False
'@ -replace "\r?\n","`r`n")
 $newMonthDV=(@'
    V33DV sh.Range("C2:C" & lastRow), xlValidateCustom, "=IFERROR(OR(C2="""",AND($A2<>"""",COUNT(C2)=1,OR(AND(C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001),AND(C2=INT(C2),C2>=100,C2<=2359,MOD(C2,100)<60)),OR(D2="""",D2*1440>IF(C2<1,C2*1440,INT(C2/100)*60+MOD(C2,100))))),FALSE)", "출근시간은 HH:MM 또는 800·0830처럼 입력하며 퇴근보다 빨라야 합니다."
    V33DV sh.Range("D2:D" & lastRow), xlValidateCustom, "=IFERROR(OR(D2="""",AND($A2<>"""",COUNT(D2)=1,OR(AND(D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001),AND(D2=INT(D2),D2>=100,D2<=2359,MOD(D2,100)<60)),OR(C2="""",IF(D2<1,D2*1440,INT(D2/100)*60+MOD(D2,100))>C2*1440))),FALSE)", "퇴근시간은 HH:MM 또는 1930처럼 입력하며 출근보다 늦어야 합니다."
    V33DV sh.Range("E2:E" & lastRow), xlValidateCustom, "=IFERROR(OR(E2="""",AND($A2<>"""",COUNT(E2)=1,OR(AND(E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),AND(E2=INT(E2),OR(AND(E2>=1,E2<=59),AND(E2>=100,E2<=2359,MOD(E2,100)<60)))))),FALSE)", "추가제외는 HH:MM 또는 30·100·130처럼 입력하세요.", True
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($hSrc,[regex]::Escape($oldMonthDV))).Count -ne 1){throw 'unexpected month DV block in V33Hardening'}
 $hSrc=$hSrc.Replace($oldMonthDV,$newMonthDV)

 $oldSetDV=(@'
    V33DV sh.Range("B4"), xlValidateCustom, "=IFERROR(AND(COUNT(B4)=1,B4>=0,B4<B5,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),FALSE)", "종료시간보다 이른 HH:MM 시작시간을 입력하세요.", False
    V33DV sh.Range("B5"), xlValidateCustom, "=IFERROR(AND(COUNT(B5)=1,B5>B4,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),FALSE)", "시작시간보다 늦은 HH:MM 종료시간을 입력하세요.", False
'@ -replace "\r?\n","`r`n")
 $newSetDV=(@'
    V33DV sh.Range("B4"), xlValidateCustom, "=IFERROR(AND(COUNT(B4)=1,OR(AND(B4>=0,B4<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),AND(B4=INT(B4),B4>=100,B4<=2359,MOD(B4,100)<60)),IF(B4<1,B4*1440,INT(B4/100)*60+MOD(B4,100))<B5*1440),FALSE)", "종료시간보다 이른 HH:MM 또는 400·600처럼 입력하세요.", False
    V33DV sh.Range("B5"), xlValidateCustom, "=IFERROR(AND(COUNT(B5)=1,OR(AND(B5>=0,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),AND(B5=INT(B5),B5>=100,B5<=2359,MOD(B5,100)<60)),IF(B5<1,B5*1440,INT(B5/100)*60+MOD(B5,100))>B4*1440),FALSE)", "시작시간보다 늦은 HH:MM 또는 2000·2300처럼 입력하세요.", False
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($hSrc,[regex]::Escape($oldSetDV))).Count -ne 1){throw 'unexpected settings DV block in V33Hardening'}
 $hSrc=$hSrc.Replace($oldSetDV,$newSetDV)

 $oldExSet=(@'
            Case 4: f = "=IFERROR(AND(COUNT(B4)=1,B4>=0,B4<B5,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),FALSE)": blank = False
            Case 5: f = "=IFERROR(AND(COUNT(B5)=1,B5>B4,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),FALSE)": blank = False
'@ -replace "\r?\n","`r`n")
 $newExSet=(@'
            Case 4: f = "=IFERROR(AND(COUNT(B4)=1,OR(AND(B4>=0,B4<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),AND(B4=INT(B4),B4>=100,B4<=2359,MOD(B4,100)<60)),IF(B4<1,B4*1440,INT(B4/100)*60+MOD(B4,100))<B5*1440),FALSE)": blank = False
            Case 5: f = "=IFERROR(AND(COUNT(B5)=1,OR(AND(B5>=0,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),AND(B5=INT(B5),B5>=100,B5<=2359,MOD(B5,100)<60)),IF(B5<1,B5*1440,INT(B5/100)*60+MOD(B5,100))>B4*1440),FALSE)": blank = False
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($hSrc,[regex]::Escape($oldExSet))).Count -ne 1){throw 'unexpected V33ExactValidation B4/B5 block'}
 $hSrc=$hSrc.Replace($oldExSet,$newExSet)

 $oldExMon=(@'
            Case 3: f = Replace("=IFERROR(OR(C@ROW@="""",AND($A@ROW@<>"""",COUNT(C@ROW@)=1,C@ROW@>=0,C@ROW@<1,ABS(C@ROW@*1440-ROUND(C@ROW@*1440,0))<0.0000001,OR(D@ROW@="""",D@ROW@>C@ROW@))),FALSE)", "@ROW@", r): blank = True
            Case 4: f = Replace("=IFERROR(OR(D@ROW@="""",AND($A@ROW@<>"""",COUNT(D@ROW@)=1,D@ROW@>=0,D@ROW@<1,ABS(D@ROW@*1440-ROUND(D@ROW@*1440,0))<0.0000001,OR(C@ROW@="""",D@ROW@>C@ROW@))),FALSE)", "@ROW@", r): blank = True
            Case 5: f = Replace("=IFERROR(AND($A@ROW@<>"""",COUNT(E@ROW@)=1,E@ROW@>=0,E@ROW@<1,ABS(E@ROW@*1440-ROUND(E@ROW@*1440,0))<0.0000001),FALSE)", "@ROW@", r): blank = False
'@ -replace "\r?\n","`r`n")
 $newExMon=(@'
            Case 3: f = Replace("=IFERROR(OR(C@ROW@="""",AND($A@ROW@<>"""",COUNT(C@ROW@)=1,OR(AND(C@ROW@>=0,C@ROW@<1,ABS(C@ROW@*1440-ROUND(C@ROW@*1440,0))<0.0000001),AND(C@ROW@=INT(C@ROW@),C@ROW@>=100,C@ROW@<=2359,MOD(C@ROW@,100)<60)),OR(D@ROW@="""",D@ROW@*1440>IF(C@ROW@<1,C@ROW@*1440,INT(C@ROW@/100)*60+MOD(C@ROW@,100))))),FALSE)", "@ROW@", r): blank = True
            Case 4: f = Replace("=IFERROR(OR(D@ROW@="""",AND($A@ROW@<>"""",COUNT(D@ROW@)=1,OR(AND(D@ROW@>=0,D@ROW@<1,ABS(D@ROW@*1440-ROUND(D@ROW@*1440,0))<0.0000001),AND(D@ROW@=INT(D@ROW@),D@ROW@>=100,D@ROW@<=2359,MOD(D@ROW@,100)<60)),OR(C@ROW@="""",IF(D@ROW@<1,D@ROW@*1440,INT(D@ROW@/100)*60+MOD(D@ROW@,100))>C@ROW@*1440))),FALSE)", "@ROW@", r): blank = True
            Case 5: f = Replace("=IFERROR(OR(E@ROW@="""",AND($A@ROW@<>"""",COUNT(E@ROW@)=1,OR(AND(E@ROW@>=0,E@ROW@<1,ABS(E@ROW@*1440-ROUND(E@ROW@*1440,0))<0.0000001),AND(E@ROW@=INT(E@ROW@),OR(AND(E@ROW@>=1,E@ROW@<=59),AND(E@ROW@>=100,E@ROW@<=2359,MOD(E@ROW@,100)<60)))))),FALSE)", "@ROW@", r): blank = True
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($hSrc,[regex]::Escape($oldExMon))).Count -ne 1){throw 'unexpected V33ExactValidation month block'}
 $hSrc=$hSrc.Replace($oldExMon,$newExMon)

 $hard.DeleteLines(1,$hard.CountOfLines);$hard.AddFromString($hSrc)

 # 4. Update ThisWorkbook: shorthand normalizer + blank E allowed (no formula in E) + no V33Reset on B change
 $thisWb=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $wSrc=[string]$thisWb.Lines(1,$thisWb.CountOfLines)

 $oldCheckMonth=(@'
    For Each v In sh.Range("B" & r & ":D" & r & ",I" & r & ":K" & r)
        If v.HasFormula Then V33CheckMonth = "입력 칸에는 참조 수식이 아닌 값을 입력하세요.": Exit Function
    Next v
    If sh.Cells(r, 5).HasFormula Then
        If CStr(sh.Cells(r, 5).Formula) <> "=IF($B" & r & "=""평일"",TIME(1,0,0),0)" Then V33CheckMonth = "제외시간은 기존 기본 수식 또는 직접 입력한 시간만 허용됩니다.": Exit Function
    End If
    If V33Blank(a) Then
        If Not V33Blank(b) Or Not V33Blank(c) Or Not V33Blank(d) Or Not V33Blank(sh.Cells(r, 9).Value2) Or Not V33Blank(j) Or Not V33Blank(k) Or Not sh.Cells(r, 5).HasFormula Or Not V33Same(e, 0) Then V33CheckMonth = "존재하지 않는 날짜에는 입력할 수 없습니다."
        Exit Function
    End If
    If Not V33NumericValue(a) Then V33CheckMonth = "날짜는 직접 변경할 수 없습니다.": Exit Function
    If a <> Fix(a) Or Year(CDate(a)) <> V33GeneratedYearValue() Or month(CDate(a)) <> m Or Day(CDate(a)) <> r - 1 Then V33CheckMonth = "날짜가 기준년도·월과 일치하지 않습니다.": Exit Function
    If V33Text(b) <> "평일" And V33Text(b) <> "휴일" Then V33CheckMonth = "평일 또는 휴일을 선택하세요.": Exit Function
    If Not V33Blank(c) Then If Not V33Minute(c) Then V33CheckMonth = "출근시간은 00:00~23:59의 HH:MM으로 입력하세요. 초는 허용되지 않습니다.": Exit Function
    If Not V33Blank(d) Then If Not V33Minute(d) Then V33CheckMonth = "퇴근시간은 00:00~23:59의 HH:MM으로 입력하세요. 초는 허용되지 않습니다.": Exit Function
    If Not V33Blank(c) And Not V33Blank(d) Then
        If d <= c Then V33CheckMonth = "퇴근시간은 출근시간보다 늦어야 합니다.": Exit Function
    End If
    If Not V33Minute(e) Then V33CheckMonth = "제외시간은 00:00~23:59의 HH:MM으로 입력하세요.": Exit Function
'@ -replace "\r?\n","`r`n")
 $newCheckMonth=(@'
    For Each v In sh.Range("B" & r & ":E" & r & ",I" & r & ":K" & r)
        If v.HasFormula Then V33CheckMonth = "입력 칸에는 참조 수식이 아닌 값을 입력하세요.": Exit Function
    Next v
    If V33Blank(a) Then
        If Not V33Blank(b) Or Not V33Blank(c) Or Not V33Blank(d) Or Not V33Blank(e) Or Not V33Blank(sh.Cells(r, 9).Value2) Or Not V33Blank(j) Or Not V33Blank(k) Then V33CheckMonth = "존재하지 않는 날짜에는 입력할 수 없습니다."
        Exit Function
    End If
    If Not V33NumericValue(a) Then V33CheckMonth = "날짜는 직접 변경할 수 없습니다.": Exit Function
    If a <> Fix(a) Or Year(CDate(a)) <> V33GeneratedYearValue() Or month(CDate(a)) <> m Or Day(CDate(a)) <> r - 1 Then V33CheckMonth = "날짜가 기준년도·월과 일치하지 않습니다.": Exit Function
    If V33Text(b) <> "평일" And V33Text(b) <> "휴일" Then V33CheckMonth = "평일 또는 휴일을 선택하세요.": Exit Function
    If Not V33Blank(c) Then If Not V33Minute(c) Then V33CheckMonth = "출근시간은 HH:MM 또는 800·0830처럼 00:00~23:59로 입력하세요. 초는 허용되지 않습니다.": Exit Function
    If Not V33Blank(d) Then If Not V33Minute(d) Then V33CheckMonth = "퇴근시간은 HH:MM 또는 1930처럼 00:00~23:59로 입력하세요. 초는 허용되지 않습니다.": Exit Function
    If Not V33Blank(c) And Not V33Blank(d) Then
        If d <= c Then V33CheckMonth = "퇴근시간은 출근시간보다 늦어야 합니다.": Exit Function
    End If
    If Not V33Blank(e) Then If Not V33Minute(e) Then V33CheckMonth = "추가제외는 HH:MM 또는 30·100·130처럼 00:00~23:59로 입력하세요.": Exit Function
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($wSrc,[regex]::Escape($oldCheckMonth))).Count -ne 1){throw 'unexpected V33CheckMonth block'}
 $wSrc=$wSrc.Replace($oldCheckMonth,$newCheckMonth)

 $oldSetCall=(@'
        Set hit = area
        msg = V33CheckSettings(sh, hit)
'@ -replace "\r?\n","`r`n")
 $newSetCall=(@'
        Set hit = area
        For Each c In hit.Cells
            If c.Row = 4 Or c.Row = 5 Then V34NormalizeTime c, False
        Next c
        msg = V33CheckSettings(sh, hit)
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($wSrc,[regex]::Escape($oldSetCall))).Count -ne 1){throw 'unexpected settings check call'}
 $wSrc=$wSrc.Replace($oldSetCall,$newSetCall)

 $oldMonLoop=(@'
        For Each c In hit.Cells
            If c.Column = 2 Then
                If Not V33Same(old(c.Row - 1, 2), c.Value2) Then
                    If Application.Intersect(Target, sh.Cells(c.Row, 5)) Is Nothing Then V33Reset sh, c.Row
                End If
            ElseIf c.Column = 5 Then
                If c.HasFormula Then c.Calculate
            End If
            If Not checked.Exists(CStr(c.Row)) Then checked.Add CStr(c.Row), c.Row
        Next c
        ' Excel raises Change before updating dependent formulas. Calculate only the
        ' affected default exclusion when its weekday/holiday input changed.
        For Each c In hit.Cells
            If c.Column = 2 Then
                If Not V33Same(old(c.Row - 1, 2), c.Value2) Then
                    If sh.Cells(c.Row, 5).HasFormula Then sh.Cells(c.Row, 5).Calculate
                End If
            End If
        Next c
'@ -replace "\r?\n","`r`n")
 $newMonLoop=(@'
        For Each c In hit.Cells
            If c.Column = 3 Or c.Column = 4 Then
                V34NormalizeTime c, False
            ElseIf c.Column = 5 Then
                V34NormalizeTime c, True
            End If
            If Not checked.Exists(CStr(c.Row)) Then checked.Add CStr(c.Row), c.Row
        Next c
'@ -replace "\r?\n","`r`n")
 if(([regex]::Matches($wSrc,[regex]::Escape($oldMonLoop))).Count -ne 1){throw 'unexpected month loop'}
 $wSrc=$wSrc.Replace($oldMonLoop,$newMonLoop)

 $normHelper=(@'

Private Function V34NormalizeTime(ByVal c As Range, ByVal allowMinOnly As Boolean) As Boolean
    Dim v As Variant, n As Long, hh As Long, mm As Long
    If c.HasFormula Then Exit Function
    v = c.Value2
    If Not V33NumericValue(v) Then Exit Function
    If v < 1 Or v <> Fix(v) Or v > 2359 Then Exit Function
    n = CLng(v)
    If allowMinOnly And n >= 1 And n <= 59 Then
        hh = 0: mm = n
    ElseIf n >= 100 And n <= 2359 And (n Mod 100) < 60 Then
        hh = n \ 100: mm = n Mod 100
    Else
        Exit Function
    End If
    c.Value2 = CDbl(TimeSerial(hh, mm, 0))
    V34NormalizeTime = True
End Function
'@ -replace "\r?\n","`r`n")
 $wSrc=$wSrc+$normHelper
 $thisWb.DeleteLines(1,$thisWb.CountOfLines);$thisWb.AddFromString($wSrc)

 # 5. Apply updated shorthand-compatible Data Validations directly via COM (no macros needed at build time)
 function Apply-CustomDV($rg,[string]$f,[string]$msg,[bool]$blank){
  $rg.Validation.Delete()
  $rg.Validation.Add(7,1,1,$f)|Out-Null # xlValidateCustom=7, xlValidAlertStop=1, xlBetween=1
  $rg.Validation.IgnoreBlank=$blank
  $rg.Validation.ShowInput=$false;$rg.Validation.ShowError=$true
  $rg.Validation.ErrorTitle='입력 오류';$rg.Validation.ErrorMessage=$msg
 }
 Apply-CustomDV $s.Range('B4') '=IFERROR(AND(COUNT(B4)=1,OR(AND(B4>=0,B4<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),AND(B4=INT(B4),B4>=100,B4<=2359,MOD(B4,100)<60)),IF(B4<1,B4*1440,INT(B4/100)*60+MOD(B4,100))<B5*1440),FALSE)' '종료시간보다 이른 HH:MM 또는 400·600처럼 입력하세요.' $false
 Apply-CustomDV $s.Range('B5') '=IFERROR(AND(COUNT(B5)=1,OR(AND(B5>=0,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),AND(B5=INT(B5),B5>=100,B5<=2359,MOD(B5,100)<60)),IF(B5<1,B5*1440,INT(B5/100)*60+MOD(B5,100))>B4*1440),FALSE)' '시작시간보다 늦은 HH:MM 또는 2000·2300처럼 입력하세요.' $false
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){29}elseif($m -in 4,6,9,11){31}else{32}
  Apply-CustomDV $sh.Range("C2:C$last") '=IFERROR(OR(C2="",AND($A2<>"",COUNT(C2)=1,OR(AND(C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001),AND(C2=INT(C2),C2>=100,C2<=2359,MOD(C2,100)<60)),OR(D2="",D2*1440>IF(C2<1,C2*1440,INT(C2/100)*60+MOD(C2,100))))),FALSE)' '출근시간은 HH:MM 또는 800·0830처럼 입력하며 퇴근보다 빨라야 합니다.' $true
  Apply-CustomDV $sh.Range("D2:D$last") '=IFERROR(OR(D2="",AND($A2<>"",COUNT(D2)=1,OR(AND(D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001),AND(D2=INT(D2),D2>=100,D2<=2359,MOD(D2,100)<60)),OR(C2="",IF(D2<1,D2*1440,INT(D2/100)*60+MOD(D2,100))>C2*1440))),FALSE)' '퇴근시간은 HH:MM 또는 1930처럼 입력하며 출근보다 늦어야 합니다.' $true
  Apply-CustomDV $sh.Range("E2:E$last") '=IFERROR(OR(E2="",AND($A2<>"",COUNT(E2)=1,OR(AND(E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),AND(E2=INT(E2),OR(AND(E2>=1,E2<=59),AND(E2>=100,E2<=2359,MOD(E2,100)<60)))))),FALSE)' '추가제외는 HH:MM 또는 30·100·130처럼 입력하세요.' $true
 }

 # 6. Update in-workbook manual & example table for v3.4(개발중)
 $guideUpdates=@(
  @('E15','사용설명서 (v3.4 개발중)'),
  @('F25','06:00·20:00처럼 입력하거나 600·0830·1930처럼 숫자 3~4자리로 단축 입력하면 자동 변환됩니다(00:00~23:59, 자정 이후 익일 퇴근 미지원).'),
  @('E26','E 추가제외'),
  @('F26','평일 기본 1시간 공제는 자동 적용되므로 평소에는 비워 둡니다. 평일에 1시간을 넘는 추가 외출(예: 30분→30 또는 00:30)이나 휴일 식사시간(예: 100 또는 01:00)이 있을 때만 입력하세요. Delete로 지울 수 있습니다.'),
  @('E31','평일 초근: 평일 기본 1시간 공제는 자동 차감되며 E열 추가제외가 있으면 함께 뺍니다. 현업(B12 예)은 08:01~08:59 조기출근도 포함해 정규 9시간+기본 1시간(총 10시간)과 추가제외를 뺍니다. 비현업(아니오)은 오전 1시간 이상 시 오후 합산, 오전 미달 시 오후 1시간 이상만 계산해 기본 1시간과 추가제외를 빼며 월 인정초근에 기본 정액분 10시간을 더합니다.'),
  @('H35','추가제외'),
  @('E51','재생성 경고에서 예를 누르면 모든 월의 출퇴근·추가제외·비고·급량 사용 및 장부 금액·비고가 초기화됩니다. 휴일 구분은 기본값으로 복원되고 사용처와 B2:B12 설정은 유지됩니다. 아니오는 기존 기록을 유지합니다.'),
  @('E54','입력 오류 창이 뜨면 안내에 따라 다시 입력하세요. 값 삭제는 Delete 키를 사용합니다. 월별 날짜 정렬, 행 삽입·삭제, 잘라내기, 수식 변경은 하지 않습니다.')
 )
 foreach($entry in $guideUpdates){SetText $s $entry[0] $entry[1]}
 # Update example table H36:H39 (추가제외: blank, 00:30, blank, blank)
 $s.Range('H36').ClearContents()|Out-Null
 $s.Range('H37').Value2=(30/1440)
 $s.Range('H38:H39').ClearContents()|Out-Null
 $xl.CalculateFullRebuild()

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
 Write-Host "BUILT_V34 $((Get-FileHash -LiteralPath $Workbook).Hash) SIZE $((Get-Item -LiteralPath $Workbook).Length)"
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)}
