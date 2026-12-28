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
 $amOk="AND($am>=60,ROUND(설정!`$B`$4*1440,0)<=ROUND(설정!`$B`$13*1440,0),ROUND($c*1440,0)<=ROUND(설정!`$B`$13*1440,0)-IF(설정!`$B`$15,1,0))"
 $pmOk="AND($pm>=60,ROUND(설정!`$B`$5*1440,0)>=ROUND(설정!`$B`$14*1440,0),ROUND($d*1440,0)>=ROUND(설정!`$B`$14*1440,0)+IF(설정!`$B`$15,1,0))"
 $nonField="MAX(0,IF($amOk,$am+$pm,IF($pmOk,$pm,0))-60-ROUND($ex*1440,0))"
 $field="MAX(0,ROUND((MIN($d,설정!`$B`$5)-MAX($c,설정!`$B`$4)-$ex)*1440,0)-600)"
 $wk="MIN(설정!`$B`$2*60,IF(설정!`$B`$12=""아니오"",$nonField,$field))/1440"
 return "=IFERROR(IF(OR($bad,$c="""",$d="""",설정!`$B`$16<>""정상""),0,IF($b=""휴일"",$hol,$wk)),0)"
}
function Build-G-Formula([int]$m){
 $a='INDEX($A:$A,ROW())';$b='INDEX($B:$B,ROW())';$c='INDEX($C:$C,ROW())';$d='INDEX($D:$D,ROW())';$e='INDEX($E:$E,ROW())';$i='INDEX($I:$I,ROW())'
 $ex="IF($e="""",0,$e)"
 $bad="OR($a="""",COUNT($a)<>1,$a<>INT($a),YEAR($a)<>V33GeneratedYear,MONTH($a)<>$m,AND($b<>""평일"",$b<>""휴일""),AND($c<>"""",OR(COUNT($c)<>1,$c<0,$c>=1,ABS($c*1440-ROUND($c*1440,0))>=0.0000001)),AND($d<>"""",OR(COUNT($d)<>1,$d<0,$d>=1,ABS($d*1440-ROUND($d*1440,0))>=0.0000001)),AND($c<>"""",$d<>"""",$d<=$c),AND($e<>"""",OR(COUNT($e)<>1,$e<0,$e>=1,ABS($e*1440-ROUND($e*1440,0))>=0.0000001)),AND($i<>"""",IF($b=""휴일"",$i<>""모두제외"",AND($i<>""오전제외"",$i<>""오후제외"",$i<>""모두제외""))))"
 $holNet="ROUND((MIN($d,설정!`$B`$5)-MAX($c,설정!`$B`$4)-$ex)*1440,0)"
 return "=IFERROR(IF(OR($bad,$a="""",설정!`$B`$16<>""정상"",설정!`$B`$17<>""정상""),0,IF($b=""휴일"",IF(AND(설정!`$B`$6=""아니오"",$c<>"""",$d<>"""",$holNet>=60,$i<>""모두제외""),1,0),IF(AND($c<>"""",ROUND(설정!`$B`$4*1440,0)<=ROUND(설정!`$B`$13*1440,0),ROUND($c*1440,0)<=ROUND(설정!`$B`$13*1440,0)-IF(설정!`$B`$15,1,0),ROUND($c*1440,0)<ROUND(설정!`$B`$5*1440,0),OR($d="""",ROUND($d*1440,0)>ROUND(설정!`$B`$4*1440,0)),$i<>""오전제외"",$i<>""모두제외""),1,0))),0)"
}
function Build-H-Formula([int]$m){
 $a='INDEX($A:$A,ROW())';$b='INDEX($B:$B,ROW())';$c='INDEX($C:$C,ROW())';$d='INDEX($D:$D,ROW())';$e='INDEX($E:$E,ROW())';$i='INDEX($I:$I,ROW())'
 $bad="OR($a="""",COUNT($a)<>1,$a<>INT($a),YEAR($a)<>V33GeneratedYear,MONTH($a)<>$m,AND($b<>""평일"",$b<>""휴일""),AND($c<>"""",OR(COUNT($c)<>1,$c<0,$c>=1,ABS($c*1440-ROUND($c*1440,0))>=0.0000001)),AND($d<>"""",OR(COUNT($d)<>1,$d<0,$d>=1,ABS($d*1440-ROUND($d*1440,0))>=0.0000001)),AND($c<>"""",$d<>"""",$d<=$c),AND($e<>"""",OR(COUNT($e)<>1,$e<0,$e>=1,ABS($e*1440-ROUND($e*1440,0))>=0.0000001)),AND($i<>"""",IF($b=""휴일"",$i<>""모두제외"",AND($i<>""오전제외"",$i<>""오후제외"",$i<>""모두제외""))))"
 return "=IFERROR(IF(OR($bad,$a="""",설정!`$B`$16<>""정상"",설정!`$B`$17<>""정상""),0,IF($b=""평일"",IF(AND($d<>"""",ROUND(설정!`$B`$5*1440,0)>=ROUND(설정!`$B`$14*1440,0),ROUND($d*1440,0)>=ROUND(설정!`$B`$14*1440,0)+IF(설정!`$B`$15,1,0),ROUND($d*1440,0)>ROUND(설정!`$B`$4*1440,0),OR($c="""",ROUND($c*1440,0)<ROUND(설정!`$B`$5*1440,0)),$i<>""오후제외"",$i<>""모두제외""),1,0),0)),0)"
}
function Build-Duty-Formula([int]$m){
 $a="V33M${m}A";$b="V33M${m}B";$c="V33M${m}C";$d="V33M${m}D";$e="V33M${m}E"
 $d1="DATE(V33GeneratedYear,$m,1)";$d2="DATE(V33GeneratedYear,$($m+1),0)"
 $base="$a,"">=""&$d1,$a,""<=""&$d2,$b,""휴일"",$c,"">=0"",$c,""<=""&TIME(9,0,0),$d,"">=""&TIME(18,0,0),$d,""<1"""
 return "=IF(설정!`$B`$6<>""예"","""",IF(설정!`$B`$16<>""정상"",""설정 오류"",COUNTIFS($base,$e,"""")+COUNTIFS($base,$e,"">=0"",$e,""<1"")))"
}
function Build-Ledger-O-Formula([int]$r){
 $pieces=@()
 for($m=1;$m -le 12;$m++){
  $j="V33M${m}J";$k="V33M${m}K";$dt="V33M${m}A"
  $pieces+="SUMPRODUCT(--(($j&"""")=(A$r&"""")),--ISNUMBER($dt),--($dt>=DATE(V33GeneratedYear,$m,1)),--($dt<=DATE(V33GeneratedYear,$($m+1),0)),--ISNUMBER($k),--($k>=0),$k)"
 }
 return "=IFERROR(IF(A$r="""",IF(COUNTA(B${r}:N$r,Q$r)>0,""사용처 누락"",""""),IF(OR(LEN(TRIM(SUBSTITUTE(A$r,CHAR(160),"" "")))=0,LEN(A$r)>255),""사용처 오류"",IF(SUMPRODUCT(--((V33Vendors&"""")=(A$r&"""")))<>1,""중복"",SUM(" + ($pieces -join ',') + ")))),""사용처 오류"")"
}
function Build-Ledger-P-Formula([int]$r){
 return "=IFERROR(IF(A$r="""",IF(COUNTA(B${r}:N$r,Q$r)>0,""사용처 누락"",""""),IF(COUNT(O$r)<>1,O$r,IF(OR(COUNTA(B${r}:N$r)<>COUNT(B${r}:N$r),MIN(B${r}:N$r)<0),""금액 오류"",IF(SUMPRODUCT(--(B${r}:N$r<>""""),--(INT(B${r}:N$r)<>B${r}:N$r))>0,""금액 오류"",SUM(B${r}:N$r)-O$r)))),""금액 오류"")"
}
function Vba-String-Expr([string]$s,[int]$chunk=180){
 $parts=@()
 for($i=0;$i -lt $s.Length;$i+=$chunk){
  $len=[Math]::Min($chunk,$s.Length-$i)
  $parts+='"'+$s.Substring($i,$len).Replace('"','""')+'"'
 }
 return ($parts -join " & _`r`n            ")
}
function Replace-Exact([string]$src,[string]$old,[string]$new,[string]$label){
 $cnt=([regex]::Matches($src,[regex]::Escape($old))).Count
 if($cnt -ne 1){throw "Replace-Exact failed ($label): expected 1 match, got $cnt"}
 return $src.Replace($old,$new)
}

$xl=New-Object -ComObject Excel.Application;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=3;$xl.EnableEvents=$false;$wb=$null;$probe=$null
try {
 $wb=$xl.Workbooks.Open($Workbook,0,$false);$s=$wb.Worksheets.Item('설정')

 # ============================================================================
 # 1. Restructure 설정 sheet: insert rows 14:16, move A13:B13 -> A16:B16
 #    B13 = 오전초과 기준시각 (08:00), B14 = 오후초과 기준시각 (19:00)
 #    B15 = 보수적 기준시각 (checkbox, default TRUE -> 오전 -1분 / 오후 +1분)
 #    B16:B19 = status block, E1:G16 = preset table, E17:K60 = guide
 # ============================================================================
 $s.Rows.Item('14:16').Insert()|Out-Null
 $s.Range('A13:B13').Cut($s.Range('A16:B16'))|Out-Null
 $s.Rows.Item('14:16').RowHeight=22
 $s.Range('A4:B5').Copy()|Out-Null
 $s.Range('A13:B14').PasteSpecial(-4122)|Out-Null # xlPasteFormats
 $s.Range('A6:B6').Copy()|Out-Null
 $s.Range('A15:B15').PasteSpecial(-4122)|Out-Null
 $s.Range('A13').Value2='오전초과 기준시각';$s.Range('B13').Value2=(8/24)
 $s.Range('A14').Value2='오후초과 기준시각';$s.Range('B14').Value2=(19/24)
 $s.Range('A15').Value2='보수적 기준시각';$s.Range('B15').Value2=$true;$s.Range('B15').NumberFormat=';;;'
 $s.Range('E5:G6').Copy()|Out-Null
 $s.Range('E14:G15').PasteSpecial(-4122)|Out-Null
 $s.Range('E7:G7').Copy()|Out-Null
 $s.Range('E16:G16').PasteSpecial(-4122)|Out-Null
 $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null
 $s.Range('E14').Value2='오전초과 기준시각';$s.Range('F14').Value2=(8/24);$s.Range('G14').Value2=(8/24)
 $s.Range('E15').Value2='오후초과 기준시각';$s.Range('F15').Value2=(19/24);$s.Range('G15').Value2=(19/24)
 $s.Range('E16').Value2='보수적 기준시각';$s.Range('F16').Value2='적용';$s.Range('G16').Value2='적용'
 # Ensure B16:B19 status formulas match exactly (B16 & B17 both check B13/B14/B15!)
 $s.Range('B16').Formula='=IFERROR(IF(AND(COUNT(B1,B2,B4,B5,B13,B14,B19)=7,B19=V33GeneratedYear,B1=INT(B1),B1>=1901,B1<=9998,B2>=0,B2<=24,B2=INT(B2),B4>=0,B4<B5,B5<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001,B13>=0,B13<B14,B14<1,ABS(B13*1440-ROUND(B13*1440,0))<0.0000001,ABS(B14*1440-ROUND(B14*1440,0))<0.0000001,OR(B6="예",B6="아니오"),OR(B12="예",B12="아니오"),ISLOGICAL(B15)),"정상","설정 오류"),"설정 오류")'
 $s.Range('B17').Formula='=IFERROR(IF(AND(COUNT(B7,B13,B14)=3,B7>=0,B7=INT(B7),B13>=0,B13<B14,B14<1,ABS(B13*1440-ROUND(B13*1440,0))<0.0000001,ABS(B14*1440-ROUND(B14*1440,0))<0.0000001,ISLOGICAL(B15),IF(B10="아니오",TRUE,IF(B10="예",AND(COUNT(B9)=1,B9>=0,B9=INT(B9)),FALSE))),"정상","설정 오류"),"설정 오류")'
 $s.Range('B18').Formula='=IFERROR(IF(AND(COUNT(B3)=1,B3>=0,B3<=744,B3=INT(B3),IF(B11="아니오",TRUE,IF(B11="예",AND(COUNT(B8)=1,B8>=0,B8<=2208,B8=INT(B8)),FALSE))),"정상","설정 오류"),"설정 오류")'
 $s.Range('B19').Formula='=V33GeneratedYear'

 # ============================================================================
 # 2. Restructure all 12 monthly sheets: insert col I (급량조정), shift I..M -> J..N
 #    Apply #2 blank E (추가제외), #3 G/H formulas & amber hint CFs
 # ============================================================================
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  $activeLast=if($m -eq 2){29}else{$last}
  $sh.Columns.Item('I').Insert()|Out-Null
  $sh.Columns.Item('I').ColumnWidth=11
  $sh.Columns.Item('J').ColumnWidth=22
  $sh.Range('H1').Copy()|Out-Null
  $sh.Range('I1').PasteSpecial(-4122)|Out-Null
  $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null
  $sh.Range('I1').Value2='급량조정'
  $sh.Range('E1').Value2='추가제외'
  $sh.Range("E2:E$last").ClearContents()|Out-Null
  $sh.Range("I2:I$last").ClearContents()|Out-Null

  # Reset stray styles/fills inherited from column H on rows below data (e.g. H33:H35 좋음/보통 -> I33:I35)
  $iTail=$sh.Range("I$($last+1):I55")
  $iTail.ClearFormats()|Out-Null
  $iTail.Style='Normal'
  $iTail.Interior.Pattern=-4142
  $iTail.Borders.LineStyle=-4142

  # Style I2:I{activeLast} cleanly matching V33MonthPresentation
  $irg=$sh.Range("I2:I$activeLast")
  $irg.Font.Name='맑은 고딕';$irg.Font.Size=11;$irg.Font.Bold=$false;$irg.Font.Italic=$false
  $irg.Font.Underline=-4142;$irg.Font.Strikethrough=$false;$irg.Font.Color=0x3D2F21
  $irg.HorizontalAlignment=-4108;$irg.VerticalAlignment=-4108;$irg.WrapText=$false
  $irg.IndentLevel=0;$irg.Orientation=0;$irg.ShrinkToFit=$false
  $irg.NumberFormat='@';$irg.Interior.Pattern=-4142
  $irg.Borders.LineStyle=-4142
  foreach($edge in 7,8,9,10,12){
   $b=$irg.Borders.Item($edge);$b.LineStyle=1;$b.Weight=2;$b.Color=0
  }
  if($m -eq 2){
   $sh.Range('I30').Borders.LineStyle=-4142
   $sh.Range('I30').Interior.Pattern=-4142
   $sh.Range('I30').NumberFormat='@'
  }
  # Keep black vertical border on I1:I{activeLast} and J1:J{activeLast}
  foreach($edge in 7,8,9,10,12){
   $b=$sh.Range("I1:I$activeLast").Borders.Item($edge);$b.LineStyle=1;$b.Weight=2;$b.Color=0
   $b2=$sh.Range("J1:J$activeLast").Borders.Item($edge);$b2.LineStyle=1;$b2.Weight=2;$b2.Color=0
  }
  # Apply normal thin black borders to K1:L1 (급량사용, 사용금액) matching A1:J1 (keep L1 right medium border shared with M1)
  foreach($edge in 7,8,9,11){
   $bk=$sh.Range('K1:L1').Borders.Item($edge);$bk.LineStyle=1;$bk.Weight=2;$bk.Color=0
  }

  # Apply v3.4 F/G/H/Duty formulas via standard .Formula (Excel 2016+ non-dynamic-array)
  $sh.Range("F2:F$last").Formula=(Build-F-Formula $m)
  $sh.Range("G2:G$last").Formula=(Build-G-Formula $m)
  $sh.Range("H2:H$last").Formula=(Build-H-Formula $m)
  $sh.Range("F$($last+4)").Formula=(Build-Duty-Formula $m)
  if($m % 3 -eq 0){
   $sh.Range("F$($last+2)").Formula=[string]$sh.Range("F$($last+2)").Formula
   $sh.Range("F$($last+3)").Formula=[string]$sh.Range("F$($last+3)").Formula
  }

  # Rebuild all 4 FormatConditions cleanly on A2:L{last} (no amber warning CF, Excel 2016 safe)
  $sh.Range("A2:L$last").FormatConditions.Delete()
  $fc=$sh.Range("A2:A$activeLast").FormatConditions.Add(2,$null,'=AND($A2<>"",$B2="휴일")')
  $fc.Interior.Color=0x00FFFF;$fc.Font.Color=0x0000FF;$fc.StopIfTrue=$true
  $fc=$sh.Range("C2:D$activeLast").FormatConditions.Add(2,$null,'=IFERROR(AND(C2<>"",OR(COUNT(C2)<>1,C2<0,C2>=1,ABS(C2*1440-ROUND(C2*1440,0))>=0.0000001,AND($C2<>"",$D2<>"",$D2<=$C2))),TRUE)')
  $fc.Interior.Color=0xE1E4FC;$fc.Font.Color=0x202099;$fc.StopIfTrue=$true
  $fc=$sh.Range("I2:I$activeLast").FormatConditions.Add(2,$null,'=IFERROR(AND($I2<>"",IF($B2="휴일",$I2<>"모두제외",AND($I2<>"오전제외",$I2<>"오후제외",$I2<>"모두제외"))),TRUE)')
  $fc.Interior.Color=0xE1E4FC;$fc.Font.Color=0x202099;$fc.StopIfTrue=$true
  $fc=$sh.Range("K2:L$activeLast").FormatConditions.Add(2,$null,'=IFERROR(OR(AND($L2<>"",OR($K2="",$A2="",COUNT($L2)<>1,$L2<0,$L2<>INT($L2))),AND($K2<>"",SUMPRODUCT(--((V33Vendors&"")=($K2&"")))<>1)),TRUE)')
  $fc.Interior.Color=0xE1E4FC;$fc.Font.Color=0x202099;$fc.StopIfTrue=$true
 }

 # ============================================================================
 # 2b. Generalize 급량 sample vendors & rewrite O2:P30 to Excel 2016 non-CSE .Formula
 # ============================================================================
 $led=$wb.Worksheets.Item('급량')
 $ledLast=$led.ListObjects.Item('V33Ledger').Range.Rows.Count
 $led.Range("A2:N$ledLast,Q2:Q$ledLast").ClearContents()|Out-Null
 $led.Range('A2').Value2='구내식당(예시)'
 $led.Range('A3').Value2='인근식당(예시)'
 $led.Range('AA2:AA30').ClearContents()|Out-Null
 $led.Range('AA2').Formula="'구내식당(예시)"
 $led.Range('AA3').Formula="'인근식당(예시)"
 $wb.Names.Item('V33VendorOptions').RefersTo="='급량'!`$AA`$2:`$AA`$3"
 for($lr=2;$lr -le $ledLast;$lr++){
  $led.Cells.Item($lr,15).Formula=(Build-Ledger-O-Formula $lr)
  $led.Cells.Item($lr,16).Formula=(Build-Ledger-P-Formula $lr)
 }

 # ============================================================================
 # 3. Update V33CompactLayout (L->M, M->N; Feb grid A1:J)
 # ============================================================================
 $cl=$wb.VBProject.VBComponents.Item('V33CompactLayout').CodeModule
 $clSrc=[string]$cl.Lines(1,$cl.CountOfLines)
 $clSrc=$clSrc.Replace('"M1:M','"N1:N').Replace('"M2:M7"','"N2:N7"').Replace('"M5"','"N5"').Replace('"M6"','"N6"').Replace('"M7"','"N7"')
 $clSrc=$clSrc.Replace('"M" & (h +','"N" & (h +').Replace('"M" & monthRow & ":M"','"N" & monthRow & ":N"').Replace('"M" & (monthRow + 1)','"N" & (monthRow + 1)')
 $clSrc=$clSrc.Replace('"L1:M7"','"M1:N7"').Replace('"L1:M','"M1:N').Replace('"L1:L','"M1:M').Replace('"L5"','"M5"')
 $clSrc=$clSrc.Replace('"L" & (h + 1) & ":M"','"M" & (h + 1) & ":N"').Replace('"L" & (h +','"M" & (h +')
 $clSrc=$clSrc.Replace('"L" & monthRow & ":M"','"M" & monthRow & ":N"').Replace('"L" & (monthRow + 1)','"M" & (monthRow + 1)')
 $clSrc=$clSrc.Replace('"A30:I30"','"A30:J30"').Replace('"A1:I"','"A1:J"')
 $cl.DeleteLines(1,$cl.CountOfLines);$cl.AddFromString($clSrc)

 # ============================================================================
 # 4. Update Module1 (V33SetLedgerFormula Excel 2016 compat, V33ApplyReset, V33RestoreMonth)
 # ============================================================================
 $mod=$wb.VBProject.VBComponents.Item('Module1').CodeModule
 $mSrc=[string]$mod.Lines(1,$mod.CountOfLines)
 $oldSetLed=(@'
Public Sub V33SetLedgerFormula(ByVal sh As Worksheet, ByVal r As Long)
    Dim m As Long, lastRow As Long, a As String, ref As String, pieces As String, j As String, k As String, dt As String, guard As String
    a = "A" & r
    For m = 1 To 12
        Select Case m
            Case 2: lastRow = 30
            Case 4, 6, 9, 11: lastRow = 31
            Case Else: lastRow = 32
        End Select
        ref = "'" & m & "월'!$"
        j = "V33M" & m & "J": k = "V33M" & m & "K": dt = "V33M" & m & "A"
        If m > 1 Then pieces = pieces & ","
        guard = "(" & dt & ">0)*(" & dt & "*1=" & dt & ")*(INT(" & dt & ")=" & dt & ")*(YEAR(" & dt & ")=V33GeneratedYear)*(MONTH(" & dt & ")=" & m & ")*(" & k & "<>"""")*(" & k & "*1=" & k & ")*(" & k & ">=0)*(INT(" & k & ")=" & k & ")"
        pieces = pieces & "SUMPRODUCT(--IFERROR((" & j & "&"""")=(" & a & "&""""),FALSE),IFERROR(" & guard & ",0),IFERROR(" & k & "*1,0))"
    Next m
    sh.Cells(r, 15).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(OR(LEN(TRIM(SUBSTITUTE(" & a & ",CHAR(160),"" "")))=0,LEN(" & a & ")>255),""사용처 오류"",IF(SUMPRODUCT(--IFERROR((V33Vendors&"""")=(" & a & "&""""),FALSE))<>1,""중복"",SUM(" & pieces & ")))),""사용처 오류"")"
    sh.Cells(r, 16).Formula2 = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(COUNT(O" & r & ")<>1,O" & r & ",IF(OR(COUNTA(B" & r & ":N" & r & ")<>COUNT(B" & r & ":N" & r & "),MIN(B" & r & ":N" & r & ")<0,SUMPRODUCT(--(B" & r & ":N" & r & "<>""""),--(INT(IFERROR(B" & r & ":N" & r & "*1,0))<>IFERROR(B" & r & ":N" & r & "*1,0)))>0),""금액 오류"",SUM(B" & r & ":N" & r & ")-O" & r & "))),""금액 오류"")"
End Sub
'@ -replace "\r?\n","`r`n")
 $newSetLed=(@'
Public Sub V33SetLedgerFormula(ByVal sh As Worksheet, ByVal r As Long)
    Dim m As Long, a As String, pieces As String, j As String, k As String, dt As String
    a = "A" & r
    For m = 1 To 12
        j = "V33M" & m & "J": k = "V33M" & m & "K": dt = "V33M" & m & "A"
        If m > 1 Then pieces = pieces & ","
        pieces = pieces & "SUMPRODUCT(--((" & j & "&"""")=(" & a & "&"""")),--ISNUMBER(" & dt & "),--(" & dt & ">=DATE(V33GeneratedYear," & m & ",1)),--(" & dt & "<=DATE(V33GeneratedYear," & (m + 1) & ",0)),--ISNUMBER(" & k & "),--(" & k & ">=0)," & k & ")"
    Next m
    sh.Cells(r, 15).Formula = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(OR(LEN(TRIM(SUBSTITUTE(" & a & ",CHAR(160),"" "")))=0,LEN(" & a & ")>255),""사용처 오류"",IF(SUMPRODUCT(--((V33Vendors&"""")=(" & a & "&"""")))<>1,""중복"",SUM(" & pieces & ")))),""사용처 오류"")"
    sh.Cells(r, 16).Formula = "=IFERROR(IF(" & a & "="""",IF(COUNTA(B" & r & ":N" & r & ",Q" & r & ")>0,""사용처 누락"",""""),IF(COUNT(O" & r & ")<>1,O" & r & ",IF(OR(COUNTA(B" & r & ":N" & r & ")<>COUNT(B" & r & ":N" & r & "),MIN(B" & r & ":N" & r & ")<0),""금액 오류"",IF(SUMPRODUCT(--(B" & r & ":N" & r & "<>""""),--(INT(B" & r & ":N" & r & ")<>B" & r & ":N" & r & "))>0,""금액 오류"",SUM(B" & r & ":N" & r & ")-O" & r & ")))),""금액 오류"")"
End Sub
'@ -replace "\r?\n","`r`n")
 $mSrc=Replace-Exact $mSrc $oldSetLed $newSetLed 'Module1 V33SetLedgerFormula Excel 2016'
 $mSrc=Replace-Exact $mSrc '모든 월의 출퇴근·제외시간·비고·급량 사용내역과' '모든 월의 출퇴근·추가제외·급량조정·비고·급량 사용내역과' 'Module1 reset msg'
 $mSrc=Replace-Exact $mSrc 'oldYear = V33GeneratedYearValue(): oldB1 = cfg.Range("B1").Formula: oldB15 = cfg.Range("B16").Formula' 'oldYear = V33GeneratedYearValue(): oldB1 = cfg.Range("B1").Formula: oldB15 = cfg.Range("B19").Formula' 'Module1 oldB19'
 $mSrc=Replace-Exact $mSrc 'snapshots(m) = V33TypedSnapshot(sh.Range("A1:M" & (lastRow + 4)))' 'snapshots(m) = V33TypedSnapshot(sh.Range("A1:N" & (lastRow + 4)))' 'Module1 snap'
 $mSrc=Replace-Exact $mSrc 'cfg.Range("B1").Value2 = requestedYear: cfg.Range("B16").Formula = "=V33GeneratedYear"' 'cfg.Range("B1").Value2 = requestedYear: cfg.Range("B19").Formula = "=V33GeneratedYear"' 'Module1 set B19'
 $mSrc=Replace-Exact $mSrc '        sh.Range("C2:D" & lastRow & ",I2:K" & lastRow).ClearContents' '        sh.Range("C2:E" & lastRow & ",I2:L" & lastRow).ClearContents' 'Module1 clear'
 $mSrc=Replace-Exact $mSrc 'cfg.Range("B1").Formula = oldB1: cfg.Range("B16").Formula = oldB15' 'cfg.Range("B1").Formula = oldB1: cfg.Range("B19").Formula = oldB15' 'Module1 rollback B19'
 $mSrc=Replace-Exact $mSrc '        If failAfterMonth = m Then Err.Raise 5, , "Injected reset failure"' "        V34ApplyMealOverrideDV sh, lastRow`r`n        If failAfterMonth = m Then Err.Raise 5, , ""Injected reset failure""" 'Module1 reset meal override DV'
 $mSrc=Replace-Exact $mSrc 'ThisWorkbook.Worksheets(CStr(m) & "월").Range("A1:M" & (endRows(m) + 4)).Formula2 = snapshots(m)' "ThisWorkbook.Worksheets(CStr(m) & ""월"").Range(""A1:N"" & (endRows(m) + 4)).Formula = snapshots(m)`r`n            V34ApplyMealOverrideDV ThisWorkbook.Worksheets(CStr(m) & ""월""), endRows(m)" 'Module1 rollback meal override DV'
 $mSrc=Replace-Exact $mSrc "    If Day(DateSerial(oldYear, 3, 0)) <> Day(DateSerial(requestedYear, 3, 0)) Then V33RefreshFebruaryGrid`r`n    ThisWorkbook.V33CaptureVendors: ThisWorkbook.V33CaptureMonths: ThisWorkbook.V33CaptureSettings" "    If Day(DateSerial(oldYear, 3, 0)) <> Day(DateSerial(requestedYear, 3, 0)) Then V33RefreshFebruaryGrid`r`n    ThisWorkbook.V33CaptureVendors: ThisWorkbook.V33CaptureMonths: ThisWorkbook.V33CaptureSettings`r`n    V34ClearUndoHistory" 'Module1 clear undo on reset'
 $mSrc=Replace-Exact $mSrc '    sh.Range("E2:E" & lastRow).Formula2R1C1 = "=IF(RC2=""평일"",TIME(1,0,0),0)"' "    sh.Range(""E2:E"" & lastRow).ClearContents`r`n    sh.Range(""I2:I"" & lastRow).ClearContents" 'Module1 E/I clear'
 $mSrc=$mSrc.Replace('.Formula2','.Formula')

 # Rebuild entire Select Case m block inside V33RestoreMonth directly from live sheets (100% formula parity!)
 $mod.DeleteLines(1,$mod.CountOfLines);$mod.AddFromString($mSrc)
 $selStart=$null;$selEnd=$null
 $vrLine=@(1..$mod.CountOfLines|Where-Object{([string]$mod.Lines($_,1)).Trim() -like 'Public Sub V33RestoreMonth*'})
 if($vrLine.Count -ne 1){throw 'unexpected V33RestoreMonth anchor'}
 for($i=$vrLine[0];$i -le $mod.CountOfLines;$i++){
  $t=([string]$mod.Lines($i,1)).Trim()
  if($null -eq $selStart -and $t -ceq 'Select Case m'){$selStart=$i}
  if($null -ne $selStart -and $t -ceq 'End Select'){$selEnd=$i;break}
 }
 if($null -eq $selStart -or $null -eq $selEnd){throw 'missing Select Case m in V33RestoreMonth'}
 $caseLines=New-Object System.Collections.Generic.List[string]
 $caseLines.Add('    Select Case m')
 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
  $caseLines.Add("        Case $m")
  $caseLines.Add('            sh.Range("F2:F" & lastRow).Formula = ' + (Vba-String-Expr ([string]$sh.Range('F2').Formula) 180))
  $caseLines.Add('            sh.Range("G2:G" & lastRow).Formula = ' + (Vba-String-Expr ([string]$sh.Range('G2').Formula) 180))
  $caseLines.Add('            sh.Range("H2:H" & lastRow).Formula = ' + (Vba-String-Expr ([string]$sh.Range('H2').Formula) 180))
  $addrs=New-Object System.Collections.Generic.List[string]
  if($m % 3 -eq 0){for($r=1;$r -le 16;$r++){$addrs.Add("M$r");$addrs.Add("N$r")}}
  else{$addrs.Add('N1');$addrs.Add('N2')}
  $addrs.Add("F$($last+1)");$addrs.Add("H$($last+1)")
  $addrs.Add("F$($last+2)");$addrs.Add("H$($last+2)")
  $addrs.Add("F$($last+3)");$addrs.Add("H$($last+3)")
  $addrs.Add("E$($last+4)");$addrs.Add("F$($last+4)");$addrs.Add("H$($last+4)")
  foreach($addr in $addrs){
   $f=[string]$sh.Range($addr).Formula
   $caseLines.Add("            V33EnsureFormula sh.Range(""$addr""), " + (Vba-String-Expr $f 180))
  }
 }
 $caseLines.Add('    End Select')
 $mod.DeleteLines($selStart,($selEnd-$selStart+1))
 $mod.InsertLines($selStart,($caseLines -join "`r`n"))

 # ============================================================================
 # 5. Update V33Hardening (shorthand DVs, I 급량조정, shifted J..L, B13:B14)
 # ============================================================================
 $hard=$wb.VBProject.VBComponents.Item('V33Hardening').CodeModule
 $hSrc=[string]$hard.Lines(1,$hard.CountOfLines)

 $hSrc=Replace-Exact $hSrc 'If sh.Range("A1").Value2 <> "날짜" Or sh.Range("K1").Value2 <> "사용금액" Then Exit Function' 'If sh.Range("A1").Value2 <> "날짜" Or sh.Range("I1").Value2 <> "급량조정" Or sh.Range("L1").Value2 <> "사용금액" Then Exit Function' 'Hardening V33LayoutIntact'

 $oldMonPres=(@'
    V33BaseAppearance sh.Range("I2:I" & lastRow), "General", xlCenter, True, False, -1, 1
    V33BaseAppearance sh.Range("J2:J" & lastRow), "@", xlCenter, True, False, -1, 0
    V33BaseAppearance sh.Range("K2:K" & lastRow), V33WonFormat(), xlCenter, False, False, -1, 0
    V33DV sh.Range("B2:B" & lastRow), xlValidateList, "평일,휴일", "평일 또는 휴일을 선택하세요.", False
    V33DV sh.Range("C2:C" & lastRow), xlValidateCustom, "=IFERROR(OR(C2="""",AND($A2<>"""",COUNT(C2)=1,C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001,OR(D2="""",D2>C2))),FALSE)", "출근시간은 HH:MM이며 퇴근보다 빨라야 합니다."
    V33DV sh.Range("D2:D" & lastRow), xlValidateCustom, "=IFERROR(OR(D2="""",AND($A2<>"""",COUNT(D2)=1,D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001,OR(C2="""",D2>C2))),FALSE)", "퇴근시간은 HH:MM이며 출근보다 늦어야 합니다."
    V33DV sh.Range("E2:E" & lastRow), xlValidateCustom, "=IFERROR(AND($A2<>"""",COUNT(E2)=1,E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),FALSE)", "제외시간은 HH:MM으로 입력하세요.", False
    V33DV sh.Range("J2:J" & lastRow), xlValidateList, "=V33VendorOptions", "등록된 급량 사용처를 선택하세요."
    V33DV sh.Range("K2:K" & lastRow), xlValidateCustom, "=IFERROR(OR(K2="""",AND($A2<>"""",$J2<>"""",COUNT(K2)=1,K2>=0,K2=INT(K2))),FALSE)", "사용처를 먼저 선택하고 0 이상의 정수 금액을 입력하세요."
    ' Rebuild the three original date/input rules to remove pasted or shifted rules.
    sh.Range("A2:K" & physicalLast).FormatConditions.Delete
    Set fc = sh.Range("A2:A" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($A2<>"""",$B2=""휴일"")")
    fc.Interior.color = RGB(255, 255, 0): fc.Font.color = RGB(255, 0, 0): fc.StopIfTrue = True
    Set fc = sh.Range("C2:D" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(AND(C2<>"""",OR(COUNT(C2)<>1,C2<0,C2>=1,ABS(C2*1440-ROUND(C2*1440,0))>=0.0000001,AND($C2<>"""",$D2<>"""",$D2<=$C2))),TRUE)")
    fc.Interior.color = RGB(252, 228, 225): fc.Font.color = RGB(153, 32, 32): fc.StopIfTrue = True
    Set fc = sh.Range("J2:K" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(OR(AND($K2<>"""",OR($J2="""",$A2="""",COUNT($K2)<>1,$K2<0,$K2<>INT($K2))),AND($J2<>"""",SUMPRODUCT(--IFERROR((V33Vendors&"""")=($J2&""""),FALSE))<>1)),TRUE)")
    fc.Interior.color = RGB(252, 228, 225): fc.Font.color = RGB(153, 32, 32): fc.StopIfTrue = True
'@ -replace "\r?\n","`r`n")
 $newMonPres=(@'
    V33BaseAppearance sh.Range("I2:I" & lastRow), "@", xlCenter, False, False, -1, 1
    V33BaseAppearance sh.Range("J2:J" & lastRow), "General", xlCenter, True, False, -1, 1
    V33BaseAppearance sh.Range("K2:K" & lastRow), "@", xlCenter, True, False, -1, 0
    V33BaseAppearance sh.Range("L2:L" & lastRow), V33WonFormat(), xlCenter, False, False, -1, 0
    V33DV sh.Range("B2:B" & lastRow), xlValidateList, "평일,휴일", "평일 또는 휴일을 선택하세요.", False
    V33DV sh.Range("C2:C" & lastRow), xlValidateCustom, "=IFERROR(OR(C2="""",AND($A2<>"""",COUNT(C2)=1,OR(AND(C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001),AND(C2=INT(C2),C2>=100,C2<=2359,MOD(C2,100)<60)),OR(D2="""",D2*1440>IF(C2<1,C2*1440,INT(C2/100)*60+MOD(C2,100))))),FALSE)", "출근시간은 HH:MM 또는 800·0830처럼 입력하며 퇴근보다 빨라야 합니다."
    V33DV sh.Range("D2:D" & lastRow), xlValidateCustom, "=IFERROR(OR(D2="""",AND($A2<>"""",COUNT(D2)=1,OR(AND(D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001),AND(D2=INT(D2),D2>=100,D2<=2359,MOD(D2,100)<60)),OR(C2="""",IF(D2<1,D2*1440,INT(D2/100)*60+MOD(D2,100))>C2*1440))),FALSE)", "퇴근시간은 HH:MM 또는 1930처럼 입력하며 출근보다 늦어야 합니다."
    V33DV sh.Range("E2:E" & lastRow), xlValidateCustom, "=IFERROR(OR(E2="""",AND($A2<>"""",COUNT(E2)=1,OR(AND(E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),AND(E2=INT(E2),OR(AND(E2>=1,E2<=59),AND(E2>=100,E2<=2359,MOD(E2,100)<60)))))),FALSE)", "추가제외는 HH:MM 또는 30·100·130처럼 입력하세요.", True
    V34ApplyMealOverrideDV sh, lastRow
    V33DV sh.Range("K2:K" & lastRow), xlValidateList, "=V33VendorOptions", "등록된 급량 사용처를 선택하세요."
    V33DV sh.Range("L2:L" & lastRow), xlValidateCustom, "=IFERROR(OR(L2="""",AND($A2<>"""",$K2<>"""",COUNT(L2)=1,L2>=0,L2=INT(L2))),FALSE)", "사용처를 먼저 선택하고 0 이상의 정수 금액을 입력하세요."
    sh.Range("A2:L" & physicalLast).FormatConditions.Delete
    Set fc = sh.Range("A2:A" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($A2<>"""",$B2=""휴일"")")
    fc.Interior.color = RGB(255, 255, 0): fc.Font.color = RGB(255, 0, 0): fc.StopIfTrue = True
    Set fc = sh.Range("C2:D" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(AND(C2<>"""",OR(COUNT(C2)<>1,C2<0,C2>=1,ABS(C2*1440-ROUND(C2*1440,0))>=0.0000001,AND($C2<>"""",$D2<>"""",$D2<=$C2))),TRUE)")
    fc.Interior.color = RGB(252, 228, 225): fc.Font.color = RGB(153, 32, 32): fc.StopIfTrue = True
    Set fc = sh.Range("I2:I" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(AND($I2<>"""",IF($B2=""휴일"",$I2<>""모두제외"",AND($I2<>""오전제외"",$I2<>""오후제외"",$I2<>""모두제외""))),TRUE)")
    fc.Interior.color = RGB(252, 228, 225): fc.Font.color = RGB(153, 32, 32): fc.StopIfTrue = True
    Set fc = sh.Range("K2:L" & lastRow).FormatConditions.Add(Type:=xlExpression, Formula1:="=IFERROR(OR(AND($L2<>"""",OR($K2="""",$A2="""",COUNT($L2)<>1,$L2<0,$L2<>INT($L2))),AND($K2<>"""",SUMPRODUCT(--((V33Vendors&"""")=($K2&"""")))<>1)),TRUE)")
    fc.Interior.color = RGB(252, 228, 225): fc.Font.color = RGB(153, 32, 32): fc.StopIfTrue = True
'@ -replace "\r?\n","`r`n")
 $hSrc=Replace-Exact $hSrc $oldMonPres $newMonPres 'Hardening V33MonthPresentation'

 $oldSetPres=(@'
Public Sub V33SettingsPresentation(ByVal sh As Worksheet)
    V33BaseAppearance sh.Range("B1:B12"), "General", xlCenter, False, True, RGB(255, 250, 231), 2
    sh.Range("B2:B3,B7:B9").NumberFormat = "0"
    sh.Range("B4:B5").NumberFormat = "hh:mm"
    V33DV sh.Range("B1"), xlValidateWholeNumber, "1901", "1901~9998의 정수 연도를 입력하세요.", False, 9998
    V33DV sh.Range("B2"), xlValidateWholeNumber, "0", "0~24 정수 시간으로 입력하세요.", False, 24
    V33DV sh.Range("B3"), xlValidateWholeNumber, "0", "0~744 정수 시간으로 입력하세요.", False, 744
    V33DV sh.Range("B4"), xlValidateCustom, "=IFERROR(AND(COUNT(B4)=1,B4>=0,B4<B5,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),FALSE)", "종료시간보다 이른 HH:MM 시작시간을 입력하세요.", False
    V33DV sh.Range("B5"), xlValidateCustom, "=IFERROR(AND(COUNT(B5)=1,B5>B4,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),FALSE)", "시작시간보다 늦은 HH:MM 종료시간을 입력하세요.", False
    V33DV sh.Range("B6"), xlValidateList, "예,아니오", "예 또는 아니오를 선택하세요.", False
    V33DV sh.Range("B7"), xlValidateWholeNumber, "0", "0 이상의 정수를 입력하세요.", False, 2147483647
    V33DV sh.Range("B8"), xlValidateWholeNumber, "0", "0~2208 정수 시간으로 입력하세요.", False, 2208
    V33DV sh.Range("B9"), xlValidateWholeNumber, "0", "0 이상의 정수를 입력하세요.", False, 2147483647
    V33DV sh.Range("B10:B12"), xlValidateList, "예,아니오", "예 또는 아니오를 선택하세요.", False
End Sub
'@ -replace "\r?\n","`r`n")
 $newSetPres=(@'
Public Sub V33SettingsPresentation(ByVal sh As Worksheet)
    V33BaseAppearance sh.Range("B1:B15"), "General", xlCenter, False, True, RGB(255, 250, 231), 2
    sh.Range("B2:B3,B7:B9").NumberFormat = "0"
    sh.Range("B4:B5,B13:B14").NumberFormat = "hh:mm"
    sh.Range("B15").NumberFormat = ";;;"
    V33DV sh.Range("B1"), xlValidateWholeNumber, "1901", "1901~9998의 정수 연도를 입력하세요.", False, 9998
    V33DV sh.Range("B2"), xlValidateWholeNumber, "0", "0~24 정수 시간으로 입력하세요.", False, 24
    V33DV sh.Range("B3"), xlValidateWholeNumber, "0", "0~744 정수 시간으로 입력하세요.", False, 744
    V33DV sh.Range("B4"), xlValidateCustom, "=IFERROR(AND(COUNT(B4)=1,OR(AND(B4>=0,B4<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),AND(B4=INT(B4),B4>=100,B4<=2359,MOD(B4,100)<60)),IF(B4<1,B4*1440,INT(B4/100)*60+MOD(B4,100))<B5*1440),FALSE)", "종료시간보다 이른 HH:MM 또는 400·600처럼 입력하세요.", False
    V33DV sh.Range("B5"), xlValidateCustom, "=IFERROR(AND(COUNT(B5)=1,OR(AND(B5>=0,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),AND(B5=INT(B5),B5>=100,B5<=2359,MOD(B5,100)<60)),IF(B5<1,B5*1440,INT(B5/100)*60+MOD(B5,100))>B4*1440),FALSE)", "시작시간보다 늦은 HH:MM 또는 2000·2300처럼 입력하세요.", False
    V33DV sh.Range("B6"), xlValidateList, "예,아니오", "예 또는 아니오를 선택하세요.", False
    V33DV sh.Range("B7"), xlValidateWholeNumber, "0", "0 이상의 정수를 입력하세요.", False, 2147483647
    V33DV sh.Range("B8"), xlValidateWholeNumber, "0", "0~2208 정수 시간으로 입력하세요.", False, 2208
    V33DV sh.Range("B9"), xlValidateWholeNumber, "0", "0 이상의 정수를 입력하세요.", False, 2147483647
    V33DV sh.Range("B10:B12"), xlValidateList, "예,아니오", "예 또는 아니오를 선택하세요.", False
    V33DV sh.Range("B13"), xlValidateCustom, "=IFERROR(AND(COUNT(B13)=1,OR(AND(B13>=0,B13<1,ABS(B13*1440-ROUND(B13*1440,0))<0.0000001),AND(B13=INT(B13),B13>=100,B13<=2359,MOD(B13,100)<60)),IF(B13<1,B13*1440,INT(B13/100)*60+MOD(B13,100))<B14*1440),FALSE)", "오후초과 기준시각보다 이른 HH:MM 또는 800처럼 입력하세요.", False
    V33DV sh.Range("B14"), xlValidateCustom, "=IFERROR(AND(COUNT(B14)=1,OR(AND(B14>=0,B14<1,ABS(B14*1440-ROUND(B14*1440,0))<0.0000001),AND(B14=INT(B14),B14>=100,B14<=2359,MOD(B14,100)<60)),IF(B14<1,B14*1440,INT(B14/100)*60+MOD(B14,100))>B13*1440),FALSE)", "오전초과 기준시각보다 늦은 HH:MM 또는 1900처럼 입력하세요.", False
    V33DV sh.Range("B15"), xlValidateCustom, "=OR(ISLOGICAL(B15),B15=""적용"",B15=""미적용"",B15=""예"",B15=""아니오"")", "보수적 기준시각은 체크박스(적용/미적용)만 허용됩니다.", False
    V34SyncConservativeCheckbox sh
End Sub
'@ -replace "\r?\n","`r`n")
 $hSrc=Replace-Exact $hSrc $oldSetPres $newSetPres 'Hardening V33SettingsPresentation'

 $oldFebRes=(@'
Public Sub V33FebruaryReserve(ByVal sh As Worksheet)
    If V33BlankDate(sh.Range("A30").Value2) Then
        sh.Range("A30:K30").Borders.LineStyle = xlNone
        sh.Range("A30:K30").Interior.Pattern = xlNone
        sh.Range("B30:E30,J30:K30").Validation.Delete
        sh.Range("E30:H30").NumberFormat = ";;;"
        With sh.Range("A29:I29").Borders(xlEdgeBottom)
            .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
        End With
    Else
        sh.Range("E30").NumberFormat = "hh:mm"
        sh.Range("F30").NumberFormat = sh.Range("F29").NumberFormat
        sh.Range("G30:H30").NumberFormat = "0"
        sh.Range("B30").Interior.color = RGB(255, 255, 255)
        sh.Range("F30:H30").Interior.color = RGB(255, 255, 255)
    End If
End Sub

' Keep the remarks grid and the two vertical separators without horizontal tail borders.
Public Sub V33MonthBorders(ByVal sh As Worksheet, ByVal lastRow As Long)
    Dim edge As Variant
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal)
        With sh.Range("I1:I" & lastRow).Borders(edge)
            .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
        End With
    Next edge
    V33MonthRails sh
End Sub

Public Sub V33MonthRails(ByVal sh As Worksheet)
    Dim cfg As Worksheet, activeLast As Long
    activeLast = 2
    Set cfg = ThisWorkbook.Worksheets("설정")
    If Val(sh.name) Mod 3 = 0 Then
        If Not IsError(cfg.Range("B10").Value2) Then If cfg.Range("B10").Value2 = "예" Then activeLast = activeLast + 7
        If Not IsError(cfg.Range("B11").Value2) Then If cfg.Range("B11").Value2 = "예" Then activeLast = activeLast + 7
    End If
    With sh.Range("J1:J50").Borders(xlEdgeLeft)
        .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
    End With
    ' The existing summary outline shares the K/L boundary. Keep it medium.
    With sh.Range("K1:K" & activeLast).Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .weight = xlMedium: .color = RGB(0, 0, 0)
    End With
    With sh.Range("K" & (activeLast + 1) & ":K50").Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
    End With
End Sub
'@ -replace "\r?\n","`r`n")
 $newFebRes=(@'
Public Sub V33FebruaryReserve(ByVal sh As Worksheet)
    If V33BlankDate(sh.Range("A30").Value2) Then
        sh.Range("A30:L30").Borders.LineStyle = xlNone
        sh.Range("A30:L30").Interior.Pattern = xlNone
        sh.Range("B30:E30,I30,K30:L30").Validation.Delete
        sh.Range("E30:H30").NumberFormat = ";;;"
        With sh.Range("A29:J29").Borders(xlEdgeBottom)
            .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
        End With
    Else
        sh.Range("E30").NumberFormat = "hh:mm"
        sh.Range("F30").NumberFormat = sh.Range("F29").NumberFormat
        sh.Range("G30:H30").NumberFormat = "0"
        sh.Range("I30").NumberFormat = "@"
        sh.Range("B30").Interior.color = RGB(255, 255, 255)
        sh.Range("F30:H30").Interior.color = RGB(255, 255, 255)
    End If
End Sub

Public Sub V33MonthBorders(ByVal sh As Worksheet, ByVal lastRow As Long)
    Dim edge As Variant
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideHorizontal)
        With sh.Range("I1:I" & lastRow).Borders(edge)
            .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
        End With
        With sh.Range("J1:J" & lastRow).Borders(edge)
            .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
        End With
    Next edge
    For Each edge In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlInsideVertical)
        With sh.Range("K1:L1").Borders(edge)
            .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
        End With
    Next edge
    V33MonthRails sh
End Sub

Public Sub V33MonthRails(ByVal sh As Worksheet)
    Dim cfg As Worksheet, activeLast As Long
    activeLast = 2
    Set cfg = ThisWorkbook.Worksheets("설정")
    If Val(sh.name) Mod 3 = 0 Then
        If Not IsError(cfg.Range("B10").Value2) Then If cfg.Range("B10").Value2 = "예" Then activeLast = activeLast + 7
        If Not IsError(cfg.Range("B11").Value2) Then If cfg.Range("B11").Value2 = "예" Then activeLast = activeLast + 7
    End If
    With sh.Range("K1:K50").Borders(xlEdgeLeft)
        .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
    End With
    With sh.Range("L1:L" & activeLast).Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .weight = xlMedium: .color = RGB(0, 0, 0)
    End With
    With sh.Range("L" & (activeLast + 1) & ":L50").Borders(xlEdgeRight)
        .LineStyle = xlContinuous: .weight = xlThin: .color = RGB(0, 0, 0)
    End With
End Sub
'@ -replace "\r?\n","`r`n")
 $hSrc=Replace-Exact $hSrc $oldFebRes $newFebRes 'Hardening Feb/Borders/Rails'

 $oldDamaged=(@'
Public Function V33AppearanceDamaged(ByVal sh As Worksheet, ByVal hit As Range) As Boolean
    Dim rg As Range, c As Range, m As Long, last As Long, fmt As String, kind As Long, list As String
    Dim align As Long, wrap As Boolean, bold As Boolean, fill As Long, expectedCF As Long, activeLast As Long, edgeColor As Long
    Dim cfg As Worksheet, physicalLast As Long
    V33AppearanceDamaged = True
    If sh.name = "설정" Then
        Set rg = Application.Intersect(hit, sh.Range("B1:B12"))
    ElseIf sh.name = "급량" Then
        last = sh.ListObjects("V33Ledger").Range.Rows.Count
        Set rg = Application.Intersect(hit, sh.Range("A2:N" & last & ",Q2:Q" & last))
    Else
        m = V33FixedMonth(sh): physicalLast = V33FixedLast(m): last = physicalLast
        If m = 2 And V33BlankDate(sh.Range("A30").Value2) Then last = 29
        Set rg = Application.Intersect(hit, sh.Range("B2:E" & physicalLast & ",I2:K" & physicalLast))
        activeLast = 2
        If m Mod 3 = 0 Then
            Set cfg = ThisWorkbook.Worksheets("설정")
            If cfg.Range("B10").Value2 = "예" Then activeLast = activeLast + 7
            If cfg.Range("B11").Value2 = "예" Then activeLast = activeLast + 7
        End If
    End If
    If rg Is Nothing Then V33AppearanceDamaged = False: Exit Function
    For Each c In rg.Cells
        fmt = "General": kind = -1: list = "": align = xlCenter: wrap = False: bold = False: fill = -1: expectedCF = 0
        If sh.name = "설정" Then
            bold = True: fill = RGB(255, 250, 231)
            Select Case c.Row
                Case 1: kind = xlValidateWholeNumber
                Case 2, 3, 7, 8, 9: fmt = "0": kind = xlValidateWholeNumber
                Case 4, 5: fmt = "hh:mm": kind = xlValidateCustom
                Case 6, 10, 11, 12: kind = xlValidateList: list = "예,아니오"
            End Select
        ElseIf sh.name = "급량" Then
            align = xlGeneral: expectedCF = 1
            Select Case c.Column
                Case 1: fmt = "@": wrap = True
                Case 17: align = xlCenter: wrap = True
                Case Else: fmt = V33WonFormat(): kind = xlValidateCustom
            End Select
        Else
            Select Case c.Column
                Case 2: fmt = "mm""월""\ dd""일""": kind = xlValidateList: list = "평일,휴일": fill = RGB(255, 255, 255)
                Case 3, 4: fmt = "hh:mm": kind = xlValidateCustom: expectedCF = 1
                Case 5: fmt = "hh:mm": kind = xlValidateCustom
                Case 9: wrap = True
                Case 10: fmt = "@": wrap = True: kind = xlValidateList: list = "=V33VendorOptions": expectedCF = 1
                Case 11: fmt = V33WonFormat(): kind = xlValidateCustom: expectedCF = 1
            End Select
            If c.Row > last Then
                fill = -1: kind = -1: list = "": expectedCF = 0
                If c.Column = 5 Then fmt = ";;;"
            End If
        End If
        If fmt = V33WonFormat() Then
            If Not V33AccountingFormatMatches(CStr(c.NumberFormat)) Then Exit Function
        Else
            If Not (Replace(c.NumberFormat, "\", "") = Replace(fmt, "\", "") Or (fmt = "General" And c.NumberFormat = "G/표준")) Then Exit Function
        End If
        If c.HorizontalAlignment <> align Or c.VerticalAlignment <> xlCenter Or c.WrapText <> wrap Then Exit Function
        With c.Font
            If .name <> "맑은 고딕" Or .Size <> 11 Or .bold <> bold Or .Italic Or .Strikethrough Or .Underline <> xlUnderlineStyleNone Or .color <> RGB(33, 47, 61) Then Exit Function
        End With
        If c.IndentLevel <> 0 Or (c.Orientation <> 0 And c.Orientation <> xlHorizontal) Or c.ShrinkToFit Then Exit Function
        If fill = -1 Then
            If c.Interior.Pattern <> xlNone Then Exit Function
        Else
            If c.Interior.Pattern <> xlSolid Or c.Interior.color <> fill Then Exit Function
        End If
        If Not V33ValidationMatches(c, kind, list) Then Exit Function
        If Not V33ExactValidation(c, kind) Then Exit Function
        If c.FormatConditions.Count <> expectedCF Then Exit Function
        If expectedCF = 1 Then
            If c.FormatConditions(1).Type <> xlExpression Then Exit Function
            If m > 0 Then
                If c.Column <= 4 Then
                    If c.FormatConditions(1).AppliesTo.Address <> sh.Range("C2:D" & last).Address Then Exit Function
                Else
                    If c.FormatConditions(1).AppliesTo.Address <> sh.Range("J2:K" & last).Address Then Exit Function
                End If
            ElseIf sh.name = "급량" Then
                If c.FormatConditions(1).AppliesTo.Address <> sh.Range("A2:Q" & last).Address Then Exit Function
            End If
        End If
        If m > 0 Then
            If c.Row <= last Then
                edgeColor = RGB(0, 0, 0)
                If c.Column >= 10 Then edgeColor = RGB(215, 220, 227)
                If Not V33Line(c, xlEdgeTop, xlThin, edgeColor) Then Exit Function
                If c.Column <= 9 Then If Not V33Line(c, xlEdgeLeft, xlThin, RGB(0, 0, 0)) Then Exit Function
            End If
            If c.Column = 10 Then If Not V33Line(c, xlEdgeLeft, xlThin, RGB(0, 0, 0)) Then Exit Function
            If c.Column = 11 Then
                If Not V33Line(c, xlEdgeRight, IIf(c.Row <= activeLast, xlMedium, xlThin), RGB(0, 0, 0)) Then Exit Function
            End If
        ElseIf sh.name = "설정" Then
            If Not V33Line(c, xlEdgeRight, xlThin, RGB(215, 220, 227)) Then Exit Function
        Else
            If Not V33Line(c, xlEdgeTop, xlThin, RGB(215, 220, 227)) Then Exit Function
        End If
        If c.Borders(xlDiagonalDown).LineStyle <> xlNone Or c.Borders(xlDiagonalUp).LineStyle <> xlNone Then Exit Function
    Next c
    V33AppearanceDamaged = False
End Function
'@ -replace "\r?\n","`r`n")
 $newDamaged=(@'
Public Function V33AppearanceDamaged(ByVal sh As Worksheet, ByVal hit As Range) As Boolean
    Dim rg As Range, c As Range, m As Long, last As Long, fmt As String, kind As Long, list As String
    Dim align As Long, wrap As Boolean, bold As Boolean, fill As Long, expectedCF As Long, activeLast As Long, edgeColor As Long
    Dim cfg As Worksheet, physicalLast As Long, cfIdx As Long
    V33AppearanceDamaged = True
    If sh.name = "설정" Then
        Set rg = Application.Intersect(hit, sh.Range("B1:B15"))
    ElseIf sh.name = "급량" Then
        last = sh.ListObjects("V33Ledger").Range.Rows.Count
        Set rg = Application.Intersect(hit, sh.Range("A2:N" & last & ",Q2:Q" & last))
    Else
        m = V33FixedMonth(sh): physicalLast = V33FixedLast(m): last = physicalLast
        If m = 2 And V33BlankDate(sh.Range("A30").Value2) Then last = 29
        Set rg = Application.Intersect(hit, sh.Range("B2:E" & physicalLast & ",I2:L" & physicalLast))
        activeLast = 2
        If m Mod 3 = 0 Then
            Set cfg = ThisWorkbook.Worksheets("설정")
            If cfg.Range("B10").Value2 = "예" Then activeLast = activeLast + 7
            If cfg.Range("B11").Value2 = "예" Then activeLast = activeLast + 7
        End If
    End If
    If rg Is Nothing Then V33AppearanceDamaged = False: Exit Function
    For Each c In rg.Cells
        fmt = "General": kind = -1: list = "": align = xlCenter: wrap = False: bold = False: fill = -1: expectedCF = 0
        If sh.name = "설정" Then
            bold = True: fill = RGB(255, 250, 231)
            Select Case c.Row
                Case 1: kind = xlValidateWholeNumber
                Case 2, 3, 7, 8, 9: fmt = "0": kind = xlValidateWholeNumber
                Case 4, 5, 13, 14: fmt = "hh:mm": kind = xlValidateCustom
                Case 6, 10, 11, 12: kind = xlValidateList: list = "예,아니오"
                Case 15: fmt = ";;;": kind = xlValidateCustom
            End Select
        ElseIf sh.name = "급량" Then
            align = xlGeneral: expectedCF = 1
            Select Case c.Column
                Case 1: fmt = "@": wrap = True
                Case 17: align = xlCenter: wrap = True
                Case Else: fmt = V33WonFormat(): kind = xlValidateCustom
            End Select
        Else
            Select Case c.Column
                Case 2: fmt = "mm""월""\ dd""일""": kind = xlValidateList: list = "평일,휴일": fill = RGB(255, 255, 255)
                Case 3, 4: fmt = "hh:mm": kind = xlValidateCustom: expectedCF = 1
                Case 5: fmt = "hh:mm": kind = xlValidateCustom
                Case 9: fmt = "@": kind = xlValidateList: list = IIf(V34IsHolidayCell(sh.Cells(c.Row, 2)), "모두제외", "오전제외,오후제외,모두제외"): expectedCF = 1
                Case 10: wrap = True
                Case 11: fmt = "@": wrap = True: kind = xlValidateList: list = "=V33VendorOptions": expectedCF = 1
                Case 12: fmt = V33WonFormat(): kind = xlValidateCustom: expectedCF = 1
            End Select
            If c.Row > last Then
                fill = -1: kind = -1: list = "": expectedCF = 0
                If c.Column = 5 Then fmt = ";;;"
            End If
        End If
        If fmt = V33WonFormat() Then
            If Not V33AccountingFormatMatches(CStr(c.NumberFormat)) Then Exit Function
        Else
            If Not (Replace(c.NumberFormat, "\", "") = Replace(fmt, "\", "") Or (fmt = "General" And c.NumberFormat = "G/표준")) Then Exit Function
        End If
        If c.HorizontalAlignment <> align Or c.VerticalAlignment <> xlCenter Or c.WrapText <> wrap Then Exit Function
        With c.Font
            If .name <> "맑은 고딕" Or .Size <> 11 Or .bold <> bold Or .Italic Or .Strikethrough Or .Underline <> xlUnderlineStyleNone Or .color <> RGB(33, 47, 61) Then Exit Function
        End With
        If c.IndentLevel <> 0 Or (c.Orientation <> 0 And c.Orientation <> xlHorizontal) Or c.ShrinkToFit Then Exit Function
        If fill = -1 Then
            If c.Interior.Pattern <> xlNone Then Exit Function
        Else
            If c.Interior.Pattern <> xlSolid Or c.Interior.color <> fill Then Exit Function
        End If
        If Not V33ValidationMatches(c, kind, list) Then Exit Function
        If Not V33ExactValidation(c, kind) Then Exit Function
        If c.FormatConditions.Count <> expectedCF Then Exit Function
        If expectedCF > 0 Then
            For cfIdx = 1 To expectedCF
                If c.FormatConditions(cfIdx).Type <> xlExpression Then Exit Function
                If m > 0 Then
                    If c.Column <= 4 Then
                        If c.FormatConditions(cfIdx).AppliesTo.Address <> sh.Range("C2:D" & last).Address Then Exit Function
                    ElseIf c.Column = 9 Then
                        If c.FormatConditions(cfIdx).AppliesTo.Address <> sh.Range("I2:I" & last).Address Then Exit Function
                    Else
                        If c.FormatConditions(cfIdx).AppliesTo.Address <> sh.Range("K2:L" & last).Address Then Exit Function
                    End If
                ElseIf sh.name = "급량" Then
                    If c.FormatConditions(cfIdx).AppliesTo.Address <> sh.Range("A2:Q" & last).Address Then Exit Function
                End If
            Next cfIdx
        End If
        If m > 0 Then
            If c.Row <= last Then
                edgeColor = RGB(0, 0, 0)
                If c.Column >= 11 And c.Row > 2 Then edgeColor = RGB(215, 220, 227)
                If Not V33Line(c, xlEdgeTop, xlThin, edgeColor) Then Exit Function
                If c.Column <= 10 Then If Not V33Line(c, xlEdgeLeft, xlThin, RGB(0, 0, 0)) Then Exit Function
            End If
            If c.Column = 11 Then If Not V33Line(c, xlEdgeLeft, xlThin, RGB(0, 0, 0)) Then Exit Function
            If c.Column = 12 Then
                If Not V33Line(c, xlEdgeRight, IIf(c.Row <= activeLast, xlMedium, xlThin), RGB(0, 0, 0)) Then Exit Function
            End If
        ElseIf sh.name = "설정" Then
            If Not V33Line(c, xlEdgeRight, xlThin, RGB(215, 220, 227)) Then Exit Function
        Else
            If Not V33Line(c, xlEdgeTop, xlThin, RGB(215, 220, 227)) Then Exit Function
        End If
        If c.Borders(xlDiagonalDown).LineStyle <> xlNone Or c.Borders(xlDiagonalUp).LineStyle <> xlNone Then Exit Function
    Next c
    V33AppearanceDamaged = False
End Function
'@ -replace "\r?\n","`r`n")
 $hSrc=Replace-Exact $hSrc $oldDamaged $newDamaged 'Hardening V33AppearanceDamaged'

 $oldExVal=(@'
    If c.Worksheet.name = "설정" Then
        Select Case c.Row
            Case 1: f = "1901": blank = False: f2 = "9998"
            Case 2: f = "0": blank = False: f2 = "24"
            Case 3: f = "0": blank = False: f2 = "744"
            Case 4: f = "=IFERROR(AND(COUNT(B4)=1,B4>=0,B4<B5,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),FALSE)": blank = False
            Case 5: f = "=IFERROR(AND(COUNT(B5)=1,B5>B4,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),FALSE)": blank = False
            Case 6: f = "예,아니오": blank = False
            Case 7: f = "0": blank = False: f2 = "2147483647"
            Case 8: f = "0": blank = False: f2 = "2208"
            Case 9: f = "0": blank = False: f2 = "2147483647"
            Case 10: f = "예,아니오": blank = False
            Case 11: f = "예,아니오": blank = False
            Case 12: f = "예,아니오": blank = False
        End Select
    ElseIf c.Worksheet.name = "급량" Then
        f = Replace(Replace("=IFERROR(OR(@CELL@="""",AND($A@ROW@<>"""",COUNT(@CELL@)=1,@CELL@>=0,@CELL@=INT(@CELL@))),FALSE)", "@ROW@", r), "@CELL@", a): blank = True
    Else
        Select Case c.Column
            Case 2: f = "평일,휴일": blank = False
            Case 3: f = Replace("=IFERROR(OR(C@ROW@="""",AND($A@ROW@<>"""",COUNT(C@ROW@)=1,C@ROW@>=0,C@ROW@<1,ABS(C@ROW@*1440-ROUND(C@ROW@*1440,0))<0.0000001,OR(D@ROW@="""",D@ROW@>C@ROW@))),FALSE)", "@ROW@", r): blank = True
            Case 4: f = Replace("=IFERROR(OR(D@ROW@="""",AND($A@ROW@<>"""",COUNT(D@ROW@)=1,D@ROW@>=0,D@ROW@<1,ABS(D@ROW@*1440-ROUND(D@ROW@*1440,0))<0.0000001,OR(C@ROW@="""",D@ROW@>C@ROW@))),FALSE)", "@ROW@", r): blank = True
            Case 5: f = Replace("=IFERROR(AND($A@ROW@<>"""",COUNT(E@ROW@)=1,E@ROW@>=0,E@ROW@<1,ABS(E@ROW@*1440-ROUND(E@ROW@*1440,0))<0.0000001),FALSE)", "@ROW@", r): blank = False
            Case 10: f = "=V33VendorOptions": blank = True
            Case 11: f = Replace("=IFERROR(OR(K@ROW@="""",AND($A@ROW@<>"""",$J@ROW@<>"""",COUNT(K@ROW@)=1,K@ROW@>=0,K@ROW@=INT(K@ROW@))),FALSE)", "@ROW@", r): blank = True
        End Select
    End If
'@ -replace "\r?\n","`r`n")
 $newExVal=(@'
    If c.Worksheet.name = "설정" Then
        Select Case c.Row
            Case 1: f = "1901": blank = False: f2 = "9998"
            Case 2: f = "0": blank = False: f2 = "24"
            Case 3: f = "0": blank = False: f2 = "744"
            Case 4: f = "=IFERROR(AND(COUNT(B4)=1,OR(AND(B4>=0,B4<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),AND(B4=INT(B4),B4>=100,B4<=2359,MOD(B4,100)<60)),IF(B4<1,B4*1440,INT(B4/100)*60+MOD(B4,100))<B5*1440),FALSE)": blank = False
            Case 5: f = "=IFERROR(AND(COUNT(B5)=1,OR(AND(B5>=0,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),AND(B5=INT(B5),B5>=100,B5<=2359,MOD(B5,100)<60)),IF(B5<1,B5*1440,INT(B5/100)*60+MOD(B5,100))>B4*1440),FALSE)": blank = False
            Case 6: f = "예,아니오": blank = False
            Case 7: f = "0": blank = False: f2 = "2147483647"
            Case 8: f = "0": blank = False: f2 = "2208"
            Case 9: f = "0": blank = False: f2 = "2147483647"
            Case 10: f = "예,아니오": blank = False
            Case 11: f = "예,아니오": blank = False
            Case 12: f = "예,아니오": blank = False
            Case 13: f = "=IFERROR(AND(COUNT(B13)=1,OR(AND(B13>=0,B13<1,ABS(B13*1440-ROUND(B13*1440,0))<0.0000001),AND(B13=INT(B13),B13>=100,B13<=2359,MOD(B13,100)<60)),IF(B13<1,B13*1440,INT(B13/100)*60+MOD(B13,100))<B14*1440),FALSE)": blank = False
            Case 14: f = "=IFERROR(AND(COUNT(B14)=1,OR(AND(B14>=0,B14<1,ABS(B14*1440-ROUND(B14*1440,0))<0.0000001),AND(B14=INT(B14),B14>=100,B14<=2359,MOD(B14,100)<60)),IF(B14<1,B14*1440,INT(B14/100)*60+MOD(B14,100))>B13*1440),FALSE)": blank = False
            Case 15: f = "=OR(ISLOGICAL(B15),B15=""적용"",B15=""미적용"",B15=""예"",B15=""아니오"")": blank = False
        End Select
    ElseIf c.Worksheet.name = "급량" Then
        f = Replace(Replace("=IFERROR(OR(@CELL@="""",AND($A@ROW@<>"""",COUNT(@CELL@)=1,@CELL@>=0,@CELL@=INT(@CELL@))),FALSE)", "@ROW@", r), "@CELL@", a): blank = True
    Else
        Select Case c.Column
            Case 2: f = "평일,휴일": blank = False
            Case 3: f = Replace("=IFERROR(OR(C@ROW@="""",AND($A@ROW@<>"""",COUNT(C@ROW@)=1,OR(AND(C@ROW@>=0,C@ROW@<1,ABS(C@ROW@*1440-ROUND(C@ROW@*1440,0))<0.0000001),AND(C@ROW@=INT(C@ROW@),C@ROW@>=100,C@ROW@<=2359,MOD(C@ROW@,100)<60)),OR(D@ROW@="""",D@ROW@*1440>IF(C@ROW@<1,C@ROW@*1440,INT(C@ROW@/100)*60+MOD(C@ROW@,100))))),FALSE)", "@ROW@", r): blank = True
            Case 4: f = Replace("=IFERROR(OR(D@ROW@="""",AND($A@ROW@<>"""",COUNT(D@ROW@)=1,OR(AND(D@ROW@>=0,D@ROW@<1,ABS(D@ROW@*1440-ROUND(D@ROW@*1440,0))<0.0000001),AND(D@ROW@=INT(D@ROW@),D@ROW@>=100,D@ROW@<=2359,MOD(D@ROW@,100)<60)),OR(C@ROW@="""",IF(D@ROW@<1,D@ROW@*1440,INT(D@ROW@/100)*60+MOD(D@ROW@,100))>C@ROW@*1440))),FALSE)", "@ROW@", r): blank = True
            Case 5: f = Replace("=IFERROR(OR(E@ROW@="""",AND($A@ROW@<>"""",COUNT(E@ROW@)=1,OR(AND(E@ROW@>=0,E@ROW@<1,ABS(E@ROW@*1440-ROUND(E@ROW@*1440,0))<0.0000001),AND(E@ROW@=INT(E@ROW@),OR(AND(E@ROW@>=1,E@ROW@<=59),AND(E@ROW@>=100,E@ROW@<=2359,MOD(E@ROW@,100)<60)))))),FALSE)", "@ROW@", r): blank = True
            Case 9: f = IIf(V34IsHolidayCell(c.Worksheet.Cells(c.Row, 2)), "모두제외", "오전제외,오후제외,모두제외"): blank = True
            Case 11: f = "=V33VendorOptions": blank = True
            Case 12: f = Replace("=IFERROR(OR(L@ROW@="""",AND($A@ROW@<>"""",$K@ROW@<>"""",COUNT(L@ROW@)=1,L@ROW@>=0,L@ROW@=INT(L@ROW@))),FALSE)", "@ROW@", r): blank = True
        End Select
    End If
'@ -replace "\r?\n","`r`n")
 $hSrc=Replace-Exact $hSrc $oldExVal $newExVal 'Hardening V33ExactValidation'
 $mealDvHelpers=(@'

Private Function V34IsHolidayCell(ByVal c As Range) As Boolean
    Dim v As Variant
    v = c.Value2
    If Not IsError(v) And Not IsEmpty(v) Then V34IsHolidayCell = (CStr(v) = "휴일")
End Function

Public Sub V34ApplyMealOverrideDVRow(ByVal sh As Worksheet, ByVal r As Long)
    If V34IsHolidayCell(sh.Cells(r, 2)) Then
        V33DV sh.Cells(r, 9), xlValidateList, "모두제외", "휴일 급량조정은 빈 칸 또는 모두제외만 선택하세요.", True
    Else
        V33DV sh.Cells(r, 9), xlValidateList, "오전제외,오후제외,모두제외", "급량조정은 빈 칸 또는 오전제외·오후제외·모두제외만 선택하세요.", True
    End If
End Sub

Public Sub V34ApplyMealOverrideDV(ByVal sh As Worksheet, ByVal lastRow As Long)
    Dim r As Long, wk As Range, hol As Range
    For r = 2 To lastRow
        If Not V33BlankDate(sh.Cells(r, 1).Value2) Then
            If V34IsHolidayCell(sh.Cells(r, 2)) Then
                If hol Is Nothing Then Set hol = sh.Cells(r, 9) Else Set hol = Application.Union(hol, sh.Cells(r, 9))
            Else
                If wk Is Nothing Then Set wk = sh.Cells(r, 9) Else Set wk = Application.Union(wk, sh.Cells(r, 9))
            End If
        End If
    Next r
    If Not wk Is Nothing Then V33DV wk, xlValidateList, "오전제외,오후제외,모두제외", "급량조정은 빈 칸 또는 오전제외·오후제외·모두제외만 선택하세요.", True
    If Not hol Is Nothing Then V33DV hol, xlValidateList, "모두제외", "휴일 급량조정은 빈 칸 또는 모두제외만 선택하세요.", True
End Sub

Public Sub V34SyncConservativeCheckbox(ByVal sh As Worksheet)
    Dim cb As CheckBox, v As Variant, wantVal As Long
    On Error Resume Next
    Set cb = sh.CheckBoxes("chkConservative")
    On Error GoTo 0
    If cb Is Nothing Then Exit Sub
    v = sh.Range("B15").Value2
    If VarType(v) = vbBoolean Then
        wantVal = IIf(CBool(v), xlOn, xlOff)
        cb.LinkedCell = ""
        cb.Value = wantVal
        cb.LinkedCell = "$B$15"
    End If
End Sub
'@ -replace "\r?\n","`r`n")
 $hSrc=($hSrc+$mealDvHelpers).Replace('.Formula2','.Formula').Replace('If f2 <> "" Then If .Formula <> f2 Then Exit Function','If f2 <> "" Then If .Formula2 <> f2 Then Exit Function')
 $hard.DeleteLines(1,$hard.CountOfLines);$hard.AddFromString($hSrc)

 # ============================================================================
 # 6. Update ThisWorkbook (shorthand, blank E, I 급량조정, shifted J..L, B13:B18)
 # ============================================================================
 $thisWb=$wb.VBProject.VBComponents.Item($wb.CodeName).CodeModule
 $wSrc=[string]$thisWb.Lines(1,$thisWb.CountOfLines)

 $wSrc=Replace-Exact $wSrc 'v33MonthStates(sh.name) = V33TypedSnapshot(sh.Range("A2:K" & lastRow))' 'v33MonthStates(sh.name) = V33TypedSnapshot(sh.Range("A2:L" & lastRow))' 'ThisWb captureMonth states'
 $wSrc=Replace-Exact $wSrc 'v33MonthValues(sh.name) = sh.Range("A2:K" & lastRow).Value2' 'v33MonthValues(sh.name) = sh.Range("A2:L" & lastRow).Value2' 'ThisWb captureMonth values'
 $wSrc=Replace-Exact $wSrc 'v33CfgState = V33TypedSnapshot(Me.Worksheets("설정").Range("B1:B12"))' 'v33CfgState = V33TypedSnapshot(Me.Worksheets("설정").Range("B1:B15"))' 'ThisWb captureSettings'
 $wSrc=Replace-Exact $wSrc 'For Each c In sh.Range("B1:B12").Cells' 'For Each c In sh.Range("B1:B15").Cells' 'ThisWb checkSettings loop'

 $oldSetEnd=(@'
            Case 9
                If V33Text(sh.Range("B10").Value2) <> "아니오" Or Not Application.Intersect(hit, sh.Cells(9, 2)) Is Nothing Then
                    If Not V33NumberRange(b, 0, 2147483647, True) Then V33CheckSettings = "분기급량상한은 0 이상의 정수로 입력하세요.": Exit Function
                End If
        End Select
    Next r
End Function
'@ -replace "\r?\n","`r`n")
 $newSetEnd=(@'
            Case 9
                If V33Text(sh.Range("B10").Value2) <> "아니오" Or Not Application.Intersect(hit, sh.Cells(9, 2)) Is Nothing Then
                    If Not V33NumberRange(b, 0, 2147483647, True) Then V33CheckSettings = "분기급량상한은 0 이상의 정수로 입력하세요.": Exit Function
                End If
        End Select
    Next r
    If Not V33Minute(sh.Range("B13").Value2) Or Not V33Minute(sh.Range("B14").Value2) Then V33CheckSettings = "오전·오후 초과 기준시각은 HH:MM 또는 800·1900처럼 입력하세요.": Exit Function
    If sh.Range("B13").Value2 >= sh.Range("B14").Value2 Then V33CheckSettings = "오후초과 기준시각은 오전초과 기준시각보다 늦어야 합니다.": Exit Function
    If VarType(sh.Range("B15").Value2) <> vbBoolean Then V33CheckSettings = "보수적 기준시각은 체크박스(TRUE/FALSE)만 허용됩니다.": Exit Function
End Function
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldSetEnd $newSetEnd 'ThisWb checkSettings B13/B14'

 $oldCheckMon=(@'
Private Function V33CheckMonth(ByVal sh As Worksheet, ByVal r As Long, ByVal m As Long) As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant, e As Variant, j As Variant, k As Variant, v As Range, matches As Long, vendors As Variant, i As Long
    a = sh.Cells(r, 1).Value2: b = sh.Cells(r, 2).Value2
    c = sh.Cells(r, 3).Value2: d = sh.Cells(r, 4).Value2: e = sh.Cells(r, 5).Value2
    j = sh.Cells(r, 10).Value2: k = sh.Cells(r, 11).Value2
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
    If IsError(sh.Cells(r, 9).Value2) Then V33CheckMonth = "비고에 Excel 오류값을 입력할 수 없습니다.": Exit Function
    If Not V33Blank(j) Then
        If Not V33NameValid(j) Then V33CheckMonth = "등록된 사용처를 선택하세요.": Exit Function
        vendors = Me.Worksheets("급량").ListObjects("V33Ledger").ListColumns(1).DataBodyRange.Value2
        For i = 1 To UBound(vendors, 1)
            If StrComp(V33Text(vendors(i, 1)), V33Text(j), vbTextCompare) = 0 Then matches = matches + 1
        Next i
        If matches <> 1 Then V33CheckMonth = "급량 장부에 등록된 사용처를 선택하세요.": Exit Function
    End If
    If Not V33Blank(k) Then
        If V33Blank(j) Then V33CheckMonth = "사용처를 먼저 선택하세요.": Exit Function
        If Not V33NumericValue(k) Then V33CheckMonth = "사용금액은 0 이상의 숫자로 입력하세요.": Exit Function
        If k < 0 Or k <> Fix(k) Then V33CheckMonth = "사용금액은 0 이상의 정수로 입력하세요.": Exit Function
    End If
End Function
'@ -replace "\r?\n","`r`n")
 $newCheckMon=(@'
Private Function V33CheckMonth(ByVal sh As Worksheet, ByVal r As Long, ByVal m As Long) As String
    Dim a As Variant, b As Variant, c As Variant, d As Variant, e As Variant, ov As Variant, noteV As Variant, j As Variant, k As Variant
    Dim v As Range, matches As Long, vendors As Variant, i As Long, ovText As String
    a = sh.Cells(r, 1).Value2: b = sh.Cells(r, 2).Value2
    c = sh.Cells(r, 3).Value2: d = sh.Cells(r, 4).Value2: e = sh.Cells(r, 5).Value2
    ov = sh.Cells(r, 9).Value2: noteV = sh.Cells(r, 10).Value2
    j = sh.Cells(r, 11).Value2: k = sh.Cells(r, 12).Value2
    For Each v In sh.Range("B" & r & ":E" & r & ",I" & r & ":L" & r)
        If v.HasFormula Then V33CheckMonth = "입력 칸에는 참조 수식이 아닌 값을 입력하세요.": Exit Function
    Next v
    If V33Blank(a) Then
        If Not V33Blank(b) Or Not V33Blank(c) Or Not V33Blank(d) Or Not V33Blank(e) Or Not V33Blank(ov) Or Not V33Blank(noteV) Or Not V33Blank(j) Or Not V33Blank(k) Then V33CheckMonth = "존재하지 않는 날짜에는 입력할 수 없습니다."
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
    If Not V33Blank(ov) Then
        If IsError(ov) Then V33CheckMonth = "급량조정은 빈 칸 또는 허용된 항목만 선택하세요.": Exit Function
        ovText = V33Text(ov)
        If V33Text(b) = "휴일" Then
            If ovText <> "모두제외" Then V33CheckMonth = "휴일 급량조정은 빈 칸 또는 모두제외만 선택하세요.": Exit Function
        Else
            If ovText <> "오전제외" And ovText <> "오후제외" And ovText <> "모두제외" Then V33CheckMonth = "급량조정은 빈 칸 또는 오전제외·오후제외·모두제외만 선택하세요.": Exit Function
        End If
    End If
    If IsError(noteV) Then V33CheckMonth = "비고에 Excel 오류값을 입력할 수 없습니다.": Exit Function
    If Not V33Blank(j) Then
        If Not V33NameValid(j) Then V33CheckMonth = "등록된 사용처를 선택하세요.": Exit Function
        vendors = Me.Worksheets("급량").ListObjects("V33Ledger").ListColumns(1).DataBodyRange.Value2
        For i = 1 To UBound(vendors, 1)
            If StrComp(V33Text(vendors(i, 1)), V33Text(j), vbTextCompare) = 0 Then matches = matches + 1
        Next i
        If matches <> 1 Then V33CheckMonth = "급량 장부에 등록된 사용처를 선택하세요.": Exit Function
    End If
    If Not V33Blank(k) Then
        If V33Blank(j) Then V33CheckMonth = "사용처를 먼저 선택하세요.": Exit Function
        If Not V33NumericValue(k) Then V33CheckMonth = "사용금액은 0 이상의 숫자로 입력하세요.": Exit Function
        If k < 0 Or k <> Fix(k) Then V33CheckMonth = "사용금액은 0 이상의 정수로 입력하세요.": Exit Function
    End If
End Function
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldCheckMon $newCheckMon 'ThisWb V33CheckMonth'

 $oldSetEvt=(@'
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
        msg = V33CheckSettings(sh, hit)
        If Len(msg) > 0 Then
            Set area = Application.Intersect(hit, sh.Range("B1:B12"))
            If Not area Is Nothing Then
                For Each c In area
                    c.Formula2 = v33CfgState(c.Row, 1)
                Next c
            End If
            V33CheckAppearance sh, hit
            Application.EnableEvents = prior
            V33InputError msg
            Exit Sub
        End If
        switchesChanged = Not V33Same(v33CfgState(10, 1), V33TypedCell(sh.Range("B10"))) Or Not V33Same(v33CfgState(11, 1), V33TypedCell(sh.Range("B11")))
        For Each c In hit.Cells
            If c.Row <= 12 Then v33CfgState(c.Row, 1) = V33TypedCell(c)
        Next c
'@ -replace "\r?\n","`r`n")
 $newSetEvt=(@'
    If sh.name = "설정" Then
        Set hit = Application.Intersect(Target, sh.Range("B1:B19"))
        If hit Is Nothing Then Exit Sub
        If IsEmpty(v33CfgState) Then V33CaptureSettings
        Application.EnableEvents = False
        V33RestoreSettingsStatus sh, hit
        Set area = Application.Intersect(hit, sh.Range("B1:B15"))
        If area Is Nothing Then
            Application.EnableEvents = prior
            Exit Sub
        End If
        Set hit = area
        For Each c In hit.Cells
            If c.Row = 4 Or c.Row = 5 Or c.Row = 13 Or c.Row = 14 Then
                V34NormalizeTime c, False
            ElseIf c.Row = 15 Then
                V34NormalizeBool c
            End If
        Next c
        msg = V33CheckSettings(sh, hit)
        If Len(msg) > 0 Then
            Set area = Application.Intersect(hit, sh.Range("B1:B15"))
            If Not area Is Nothing Then
                For Each c In area
                    c.Formula2 = v33CfgState(c.Row, 1)
                Next c
            End If
            If Not Application.Intersect(hit, sh.Range("B15")) Is Nothing Then
                sh.Range("B15").NumberFormat = ";;;"
                V34SyncConservativeCheckbox sh
            End If
            V33CheckAppearance sh, hit
            Application.EnableEvents = prior
            V33InputError msg
            Exit Sub
        End If
        Dim oldCfg As Variant
        oldCfg = v33CfgState
        switchesChanged = Not V33Same(v33CfgState(10, 1), V33TypedCell(sh.Range("B10"))) Or Not V33Same(v33CfgState(11, 1), V33TypedCell(sh.Range("B11")))
        For Each c In hit.Cells
            If c.Row <= 15 Then v33CfgState(c.Row, 1) = V33TypedCell(c)
        Next c
        If Not Application.Intersect(hit, sh.Range("B15")) Is Nothing Then
            sh.Range("B15").NumberFormat = ";;;"
            V34SyncConservativeCheckbox sh
        End If
        V34PushSettingsUndo oldCfg, v33CfgState, switchesChanged
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldSetEvt $newSetEvt 'ThisWb settings event'

 $oldHdrGuard='        If Not Application.Intersect(Target, sh.Range("A1:A" & lastRow & ",K1,E" & (lastRow + 1) & ":G" & (lastRow + 4))) Is Nothing Then'
 $newHdrGuard=(@'
        Dim lblHit As Range
        Set lblHit = Application.Intersect(Target, sh.Range("A1:L1,E" & (lastRow + 1) & ":E" & (lastRow + 4) & ",G" & (lastRow + 1) & ":G" & (lastRow + 4)))
        If Not lblHit Is Nothing Then
            If Target.Columns.Count < sh.Columns.Count And Target.Rows.Count < sh.Rows.Count Then
                Application.EnableEvents = False
                If V34RestoreMonthLabels(sh, lastRow, lblHit) Then
                    V33InputError sh.name & ": 제목·요약 라벨은 변경할 수 없어 원래 값으로 복원했습니다."
                End If
                Application.EnableEvents = prior
            End If
        End If
        If Not Application.Intersect(Target, sh.Range("A1:A" & lastRow & ",I1,L1,E" & (lastRow + 1) & ":G" & (lastRow + 4))) Is Nothing Then
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldHdrGuard $newHdrGuard 'ThisWb header guard'
 $wSrc=$wSrc.Replace('Set hit = Application.Intersect(Target, sh.Range("B2:E" & lastRow & ",I2:K" & lastRow))','Set hit = Application.Intersect(Target, sh.Range("B2:E" & lastRow & ",I2:L" & lastRow))')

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
            If c.Column = 2 Then
                If V33Text(c.Value2) = "휴일" And Application.Intersect(Target, sh.Cells(c.Row, 9)) Is Nothing Then
                    If V33Text(sh.Cells(c.Row, 9).Value2) = "오전제외" Or V33Text(sh.Cells(c.Row, 9).Value2) = "오후제외" Then
                        sh.Cells(c.Row, 9).ClearContents
                    End If
                End If
            ElseIf c.Column = 3 Or c.Column = 4 Then
                V34NormalizeTime c, False
            ElseIf c.Column = 5 Then
                V34NormalizeTime c, True
            End If
            If Not checked.Exists(CStr(c.Row)) Then checked.Add CStr(c.Row), c.Row
        Next c
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldMonLoop $newMonLoop 'ThisWb month loop'
 $oldPostMon='        V33CaptureMonthInputs sh, hit'
 $newPostMon=(@'
        Dim uTouched As Range, uState As Variant, uCells() As Variant, uCnt As Long, uHasB As Boolean, uChanged As Boolean
        uState = v33MonthStates(sh.name)
        Set uTouched = hit
        For Each c In hit.Cells
            If c.Column = 2 Then
                uHasB = True
                V34ApplyMealOverrideDVRow sh, c.Row
                Set uTouched = Application.Union(uTouched, sh.Cells(c.Row, 9))
            End If
        Next c
        ReDim uCells(1 To uTouched.Cells.Count)
        uCnt = 0
        For Each c In uTouched.Cells
            uCnt = uCnt + 1
            Dim uNewVal As Variant
            uNewVal = V33TypedCell(c)
            If Not V33Same(uState(c.Row - 1, c.Column), uNewVal) Then uChanged = True
            uCells(uCnt) = Array(c.Row, c.Column, uState(c.Row - 1, c.Column), uNewVal)
        Next c
        V33CaptureMonthInputs sh, hit
        If uChanged Then V34PushMonthUndo sh.name, uCells, uHasB
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldPostMon $newPostMon 'ThisWb sync I DV on B change'

 $oldFastLed=(@'
    For Each c In hit.Cells
        v33LedgerState(c.Row - 1, c.Column) = V33TypedCell(c)
        v33LedgerValues(c.Row - 1, c.Column) = c.Value2
    Next c
    V33CheckAppearance sh, hit
    V33FastLedger = True
'@ -replace "\r?\n","`r`n")
 $newFastLed=(@'
    Dim lCells() As Variant, lCnt As Long, lChanged As Boolean, lNew As Variant
    ReDim lCells(1 To hit.Cells.Count)
    lCnt = 0
    For Each c In hit.Cells
        lCnt = lCnt + 1
        lNew = V33TypedCell(c)
        If Not V33Same(v33LedgerState(c.Row - 1, c.Column), lNew) Then lChanged = True
        lCells(lCnt) = Array(c.Row, c.Column, v33LedgerState(c.Row - 1, c.Column), lNew)
        v33LedgerState(c.Row - 1, c.Column) = lNew
        v33LedgerValues(c.Row - 1, c.Column) = c.Value2
    Next c
    V33CheckAppearance sh, hit
    If lChanged Then V34PushLedgerUndo lCells
    V33FastLedger = True
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldFastLed $newFastLed 'ThisWb V33FastLedger undo hook'

 $wSrc=Replace-Exact $wSrc 'sh.Range("A2:K" & V33FixedLast(m)).Formula2 = v33MonthStates(sh.name)' 'sh.Range("A2:L" & V33FixedLast(m)).Formula2 = v33MonthStates(sh.name)' 'ThisWb restore fixed cal'
 $wSrc=$wSrc.Replace('Range("J2:J" & V33LastRow(','Range("K2:K" & V33LastRow(')

 $oldOpen=(@'
    Dim btn As Shape
    On Error Resume Next
    Set btn = Me.Worksheets("설정").Shapes("btnRegenerate")
    On Error GoTo 0
    If btn Is Nothing Then SetupRegenerateButton
End Sub
'@ -replace "\r?\n","`r`n")
 $newOpen=(@'
    Dim btn As Shape, btnImp As Shape, cbCons As Shape
    On Error Resume Next
    Set btn = Me.Worksheets("설정").Shapes("btnRegenerate")
    Set btnImp = Me.Worksheets("설정").Shapes("btnImportInsarang")
    Set cbCons = Me.Worksheets("설정").Shapes("chkConservative")
    On Error GoTo 0
    If btn Is Nothing Then SetupRegenerateButton
    If btnImp Is Nothing Then SetupImportButton
    If cbCons Is Nothing Then SetupConservativeCheckBox
    V34BindUndoKeys
End Sub

Private Sub Workbook_Activate()
    V34BindUndoKeys
End Sub

Private Sub Workbook_Deactivate()
    V34UnbindUndoKeys
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    V34UnbindUndoKeys
End Sub
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldOpen $newOpen 'ThisWb Workbook_Open'

 $oldStatus=(@'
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
 $newStatus=(@'
Private Sub V33RestoreSettingsStatus(ByVal sh As Worksheet, ByVal hit As Range)
    If Not Application.Intersect(hit, sh.Range("B16")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B16"), "=IFERROR(IF(AND(COUNT(B1,B2,B4,B5,B13,B14,B19)=7,B19=V33GeneratedYear,B1=INT(B1),B1>=1901,B1<=9998,B2>=0,B2<=24,B2=INT(B2),B4>=0,B4<B5,B5<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001,B13>=0,B13<B14,B14<1,ABS(B13*1440-ROUND(B13*1440,0))<0.0000001,ABS(B14*1440-ROUND(B14*1440,0))<0.0000001,OR(B6=""예"",B6=""아니오""),OR(B12=""예"",B12=""아니오""),ISLOGICAL(B15)),""정상"",""설정 오류""),""설정 오류"")"
    End If
    If Not Application.Intersect(hit, sh.Range("B17")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B17"), "=IFERROR(IF(AND(COUNT(B7,B13,B14)=3,B7>=0,B7=INT(B7),B13>=0,B13<B14,B14<1,ABS(B13*1440-ROUND(B13*1440,0))<0.0000001,ABS(B14*1440-ROUND(B14*1440,0))<0.0000001,ISLOGICAL(B15),IF(B10=""아니오"",TRUE,IF(B10=""예"",AND(COUNT(B9)=1,B9>=0,B9=INT(B9)),FALSE))),""정상"",""설정 오류""),""설정 오류"")"
    End If
    If Not Application.Intersect(hit, sh.Range("B18")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B18"), "=IFERROR(IF(AND(COUNT(B3)=1,B3>=0,B3<=744,B3=INT(B3),IF(B11=""아니오"",TRUE,IF(B11=""예"",AND(COUNT(B8)=1,B8>=0,B8<=2208,B8=INT(B8)),FALSE))),""정상"",""설정 오류""),""설정 오류"")"
    End If
    If Not Application.Intersect(hit, sh.Range("B19")) Is Nothing Then
        V33EnsureCellFormula sh.Range("B19"), "=V33GeneratedYear"
    End If
End Sub
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldStatus $newStatus 'ThisWb V33RestoreSettingsStatus'

 $oldResetSub=(@'
Private Sub V33Reset(ByVal sh As Object, ByVal r As Long)
    Dim f As String
    f = "=IF($B" & r & "=""" & ChrW(&HD3C9) & ChrW(&HC77C) & """,TIME(1,0,0),0)"
    If IsError(sh.Cells(r, 5).Formula) Then
        sh.Cells(r, 5).Formula = f
    ElseIf CStr(sh.Cells(r, 5).Formula) <> f Then
        sh.Cells(r, 5).Formula = f
    End If
End Sub
'@ -replace "\r?\n","`r`n")
 $wSrc=Replace-Exact $wSrc $oldResetSub '' 'ThisWb remove dead V33Reset'
 $wSrc=$wSrc.Replace("    For Each c In hit.Cells`r`n        If c.Column = 2 Then Set touched = Application.Union(touched, sh.Cells(c.Row, 5))`r`n    Next c`r`n","    For Each c In hit.Cells`r`n        If c.Column = 2 Then Set touched = Application.Union(touched, sh.Cells(c.Row, 9))`r`n    Next c`r`n")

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

Private Sub V34NormalizeBool(ByVal c As Range)
    Dim t As String
    If c.HasFormula Then Exit Sub
    If VarType(c.Value2) = vbBoolean Then Exit Sub
    If IsError(c.Value2) Or IsEmpty(c.Value2) Then Exit Sub
    t = Trim$(CStr(c.Value2))
    If t = "적용" Or t = "적용 (±1분)" Or t = "예" Then
        c.Value2 = True
    ElseIf t = "미적용" Or t = "아니오" Then
        c.Value2 = False
    End If
End Sub

Private Function V34RestoreMonthLabels(ByVal sh As Worksheet, ByVal lastRow As Long, ByVal hit As Range) As Boolean
    Dim c As Range, hdrs As Variant, expected As String, wantFormula As Boolean
    hdrs = Array("날짜", "휴일여부", "출근시간", "퇴근시간", "추가제외", "일일초과", "오전급량", "오후급량", "급량조정", "비고", "급량사용", "사용금액")
    For Each c In hit.Cells
        wantFormula = False
        expected = ""
        If c.Row = 1 And c.Column >= 1 And c.Column <= 12 Then
            expected = CStr(hdrs(c.Column - 1))
        ElseIf c.Column = 5 Then
            Select Case c.Row - lastRow
                Case 1: expected = "인정초근"
                Case 2: expected = "상한미달"
                Case 3: expected = "상한초과"
                Case 4: expected = "=IF(설정!$B$6=""예"",""휴근"","""")": wantFormula = True
            End Select
        ElseIf c.Column = 7 Then
            Select Case c.Row - lastRow
                Case 1: expected = "인정급량"
                Case 2: expected = "상한미달"
                Case 3: expected = "상한초과"
                Case 4: expected = "발생급량"
            End Select
        End If
        If Len(expected) > 0 Then
            If wantFormula Then
                If (Not c.HasFormula) Or CStr(c.Formula) <> expected Then
                    c.Formula = expected
                    V34RestoreMonthLabels = True
                End If
            Else
                If c.HasFormula Or V33Text(c.Value2) <> expected Then
                    c.Value2 = expected
                    V34RestoreMonthLabels = True
                End If
            End If
        End If
    Next c
End Function

Public Sub V34SyncConservativeState()
    Dim oldCfg As Variant
    If Not IsEmpty(v33CfgState) Then
        oldCfg = v33CfgState
        v33CfgState(15, 1) = V33TypedCell(Me.Worksheets("설정").Range("B15"))
        If Not V33Same(oldCfg(15, 1), v33CfgState(15, 1)) Then
            V34PushSettingsUndo oldCfg, v33CfgState, False
        End If
    End If
End Sub

Public Sub V33SyncMonthCache(ByVal sh As Worksheet)
    V33CaptureMonth sh, V33LastRow(sh)
End Sub
'@ -replace "\r?\n","`r`n")
 $wSrc=($wSrc+$normHelper).Replace('.Formula2','.Formula')
 $thisWb.DeleteLines(1,$thisWb.CountOfLines);$thisWb.AddFromString($wSrc)

 # ============================================================================
 # 7. Add V34Undo & V34Insarang modules, V34ImportPreviewForm UserForm, & buttons
 # ============================================================================
 $undoComp=$wb.VBProject.VBComponents.Add(1) # vbext_ct_StdModule
 $undoComp.Name='V34Undo'
 $undoSrc=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'V34Undo.bas'),[Text.UTF8Encoding]::new($false))
 $undoComp.CodeModule.AddFromString($undoSrc)

 $frm=$wb.VBProject.VBComponents.Add(3) # vbext_ct_MSForm
 $frm.Name='V34ImportPreviewForm'
 $frm.Properties.Item('Caption').Value='인사랑 가져오기 미리보기'
 $frm.Properties.Item('Width').Value=640
 $frm.Properties.Item('Height').Value=460
 $tb=$frm.Designer.Controls.Add('Forms.TextBox.1','txtPreview',$true)
 $tb.Left=12;$tb.Top=12;$tb.Width=608;$tb.Height=374
 $tb.MultiLine=$true;$tb.WordWrap=$true;$tb.ScrollBars=2;$tb.Locked=$true
 $b1=$frm.Designer.Controls.Add('Forms.CommandButton.1','btnOverwrite',$true)
 $b1.Left=12;$b1.Top=394;$b1.Width=200;$b1.Height=30;$b1.Caption='확인 (덮어쓰기 반영)'
 $b2=$frm.Designer.Controls.Add('Forms.CommandButton.1','btnFillOnly',$true)
 $b2.Left=220;$b2.Top=394;$b2.Width=196;$b2.Height=30;$b2.Caption='빈 날짜만 채우기'
 $b3=$frm.Designer.Controls.Add('Forms.CommandButton.1','btnCancel',$true)
 $b3.Left=424;$b3.Top=394;$b3.Width=196;$b3.Height=30;$b3.Caption='취소';$b3.Cancel=$true
 $frmCode=(@'
Option Explicit
Public UserChoice As String

Private Sub UserForm_Initialize()
    UserChoice = "cancel"
    Me.txtPreview.Font.Name = "굴림체": Me.txtPreview.Font.Size = 9.5
    Me.btnOverwrite.Font.Name = "맑은 고딕": Me.btnOverwrite.Font.Size = 9.5
    Me.btnFillOnly.Font.Name = "맑은 고딕": Me.btnFillOnly.Font.Size = 9.5
    Me.btnCancel.Font.Name = "맑은 고딕": Me.btnCancel.Font.Size = 9.5
End Sub

Private Sub btnOverwrite_Click()
    UserChoice = "overwrite"
    Me.Hide
End Sub

Private Sub btnFillOnly_Click()
    UserChoice = "fill"
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    UserChoice = "cancel"
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        UserChoice = "cancel"
        Cancel = True
        Me.Hide
    End If
End Sub
'@ -replace "\r?\n","`r`n")
 $frm.CodeModule.AddFromString($frmCode)

 $insComp=$wb.VBProject.VBComponents.Add(1) # vbext_ct_StdModule
 $insComp.Name='V34Insarang'
 $insSrc=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'V34Insarang.bas'),[Text.UTF8Encoding]::new($false))
 $insComp.CodeModule.AddFromString($insSrc)
 try{$s.Buttons('btnImportInsarang').Delete()|Out-Null}catch{}
 $tgt=$s.Range('C2:C3')
 $btn=$s.Buttons().Add($tgt.Left,($tgt.Top+4),$tgt.Width,($tgt.Height-4))
 $btn.Name='btnImportInsarang'
 $btn.Caption='인사랑 가져오기'
 $btn.OnAction='ImportInsarangInteractive'
 try{$s.CheckBoxes('chkConservative').Delete()|Out-Null}catch{}
 $cbTgt=$s.Range('B15')
 $cb=$s.CheckBoxes().Add(($cbTgt.Left+8),($cbTgt.Top+2),($cbTgt.Width-14),($cbTgt.Height-4))
 $cb.Name='chkConservative'
 $cb.Caption='적용 (±1분)'
 $cb.LinkedCell='$B$15'
 $cb.Value=1
 $cb.Placement=1
 $cb.OnAction='V34OnConservativeToggle'

 # ============================================================================
 # 8. Apply exact Data Validations directly via Excel COM
 # ============================================================================
 function Apply-DV($rg,[int]$kind,[string]$f,[string]$msg,[bool]$blank){
  $rg.Validation.Delete()
  $rg.Validation.Add($kind,1,1,$f)|Out-Null # xlValidAlertStop=1, xlBetween=1
  $rg.Validation.IgnoreBlank=$blank
  $rg.Validation.ShowInput=$false;$rg.Validation.ShowError=$true
  $rg.Validation.ErrorTitle='입력 오류';$rg.Validation.ErrorMessage=$msg
 }
 Apply-DV $s.Range('B4') 7 '=IFERROR(AND(COUNT(B4)=1,OR(AND(B4>=0,B4<1,ABS(B4*1440-ROUND(B4*1440,0))<0.0000001),AND(B4=INT(B4),B4>=100,B4<=2359,MOD(B4,100)<60)),IF(B4<1,B4*1440,INT(B4/100)*60+MOD(B4,100))<B5*1440),FALSE)' '종료시간보다 이른 HH:MM 또는 400·600처럼 입력하세요.' $false
 Apply-DV $s.Range('B5') 7 '=IFERROR(AND(COUNT(B5)=1,OR(AND(B5>=0,B5<1,ABS(B5*1440-ROUND(B5*1440,0))<0.0000001),AND(B5=INT(B5),B5>=100,B5<=2359,MOD(B5,100)<60)),IF(B5<1,B5*1440,INT(B5/100)*60+MOD(B5,100))>B4*1440),FALSE)' '시작시간보다 늦은 HH:MM 또는 2000·2300처럼 입력하세요.' $false
 Apply-DV $s.Range('B13') 7 '=IFERROR(AND(COUNT(B13)=1,OR(AND(B13>=0,B13<1,ABS(B13*1440-ROUND(B13*1440,0))<0.0000001),AND(B13=INT(B13),B13>=100,B13<=2359,MOD(B13,100)<60)),IF(B13<1,B13*1440,INT(B13/100)*60+MOD(B13,100))<B14*1440),FALSE)' '오후초과 기준시각보다 이른 HH:MM 또는 800처럼 입력하세요.' $false
 Apply-DV $s.Range('B14') 7 '=IFERROR(AND(COUNT(B14)=1,OR(AND(B14>=0,B14<1,ABS(B14*1440-ROUND(B14*1440,0))<0.0000001),AND(B14=INT(B14),B14>=100,B14<=2359,MOD(B14,100)<60)),IF(B14<1,B14*1440,INT(B14/100)*60+MOD(B14,100))>B13*1440),FALSE)' '오전초과 기준시각보다 늦은 HH:MM 또는 1900처럼 입력하세요.' $false
 Apply-DV $s.Range('B15') 7 '=OR(ISLOGICAL(B15),B15="적용",B15="미적용",B15="예",B15="아니오")' '보수적 기준시각은 체크박스(적용/미적용)만 허용됩니다.' $false

 foreach($m in 1..12){
  $sh=$wb.Worksheets.Item("${m}월")
  $activeLast=if($m -eq 2){29}elseif($m -in 4,6,9,11){31}else{32}
  Apply-DV $sh.Range("C2:C$activeLast") 7 '=IFERROR(OR(C2="",AND($A2<>"",COUNT(C2)=1,OR(AND(C2>=0,C2<1,ABS(C2*1440-ROUND(C2*1440,0))<0.0000001),AND(C2=INT(C2),C2>=100,C2<=2359,MOD(C2,100)<60)),OR(D2="",D2*1440>IF(C2<1,C2*1440,INT(C2/100)*60+MOD(C2,100))))),FALSE)' '출근시간은 HH:MM 또는 800·0830처럼 입력하며 퇴근보다 빨라야 합니다.' $true
  Apply-DV $sh.Range("D2:D$activeLast") 7 '=IFERROR(OR(D2="",AND($A2<>"",COUNT(D2)=1,OR(AND(D2>=0,D2<1,ABS(D2*1440-ROUND(D2*1440,0))<0.0000001),AND(D2=INT(D2),D2>=100,D2<=2359,MOD(D2,100)<60)),OR(C2="",IF(D2<1,D2*1440,INT(D2/100)*60+MOD(D2,100))>C2*1440))),FALSE)' '퇴근시간은 HH:MM 또는 1930처럼 입력하며 출근보다 늦어야 합니다.' $true
  Apply-DV $sh.Range("E2:E$activeLast") 7 '=IFERROR(OR(E2="",AND($A2<>"",COUNT(E2)=1,OR(AND(E2>=0,E2<1,ABS(E2*1440-ROUND(E2*1440,0))<0.0000001),AND(E2=INT(E2),OR(AND(E2>=1,E2<=59),AND(E2>=100,E2<=2359,MOD(E2,100)<60)))))),FALSE)' '추가제외는 HH:MM 또는 30·100·130처럼 입력하세요.' $true
  $wkRg=$null;$holRg=$null
  for($r=2;$r -le $activeLast;$r++){
   $cell=$sh.Cells.Item($r,9)
   if([string]$sh.Cells.Item($r,2).Value2 -ceq '휴일'){
    if($null -eq $holRg){$holRg=$cell}else{$holRg=$xl.Union($holRg,$cell)}
   }else{
    if($null -eq $wkRg){$wkRg=$cell}else{$wkRg=$xl.Union($wkRg,$cell)}
   }
  }
  if($null -ne $wkRg){Apply-DV $wkRg 3 '오전제외,오후제외,모두제외' '급량조정은 빈 칸 또는 오전제외·오후제외·모두제외만 선택하세요.' $true}
  if($null -ne $holRg){Apply-DV $holRg 3 '모두제외' '휴일 급량조정은 빈 칸 또는 모두제외만 선택하세요.' $true}
  Apply-DV $sh.Range("K2:K$activeLast") 3 '=V33VendorOptions' '등록된 급량 사용처를 선택하세요.' $true
  Apply-DV $sh.Range("L2:L$activeLast") 7 '=IFERROR(OR(L2="",AND($A2<>"",$K2<>"",COUNT(L2)=1,L2>=0,L2=INT(L2))),FALSE)' '사용처를 먼저 선택하고 0 이상의 정수 금액을 입력하세요.' $true
  if($m -eq 2){try{$sh.Range('B30:E30,I30,K30:L30').Validation.Delete()}catch{}}
 }

 # ============================================================================
 # 9. Update in-workbook manual (H4:K16 + E17:K60) for all improvements + B15 checkbox
 # ============================================================================
 # Align '처음 사용하기' bottom box H10:K16 flush with E16:G16 preset table (left divider only, matching H2:K9)
 $s.Range('H10:K13').UnMerge()
 $s.Range('H10:K16').Merge()
 $s.Range('H10:K16').Borders.Item(9).LineStyle=-4142
 $s.Range('H10:K16').Borders.Item(10).LineStyle=-4142
 $s.Range('H10:K16').Borders.Item(7).LineStyle=1;$s.Range('H10:K16').Borders.Item(7).Weight=2;$s.Range('H10:K16').Borders.Item(7).Color=0xE3DCD7

 # Create section 8 (인사랑 가져오기) cleanly at E59:K60 by copying styles from E56:K57
 $s.Range('E56:K56').Copy()|Out-Null;$s.Range('E59:K59').PasteSpecial(-4122)|Out-Null
 $s.Range('E57:K57').Copy()|Out-Null;$s.Range('E60:K60').PasteSpecial(-4122)|Out-Null
 $xl.GetType().InvokeMember('CutCopyMode','SetProperty',$null,$xl,@($false))|Out-Null
 $s.Rows.Item(59).RowHeight=23
 $s.Rows.Item(60).RowHeight=42

 $guideUpdates=@(
  @('H2','1. 파일을 닫고 탐색기에서 우클릭 > 속성 > 일반 > 차단 해제. Excel 2016 이상 데스크톱에서 매크로를 허용하세요.'),
  @('H4','2. 현업 F2:F16 또는 비현업 G2:G16을 복사해 B1에 Ctrl+V로 붙여넣으세요(연도 유지 시 F3:F16·G3:G16 → B2).'),
  @('H8','4. B2:B15를 부서 기준에 맞게 조정하고 해당 월 시트에 출퇴근시간을 입력하세요.'),
  @('H10','B2:B15 변경은 모든 월에 적용됩니다. B16:B18이 정상인지, B19가 사용할 연도인지 확인하세요. 인사랑 초과근무목록은 C2:C3 버튼으로 가져올 수 있습니다.'),
  @('E18','사용설명서 (v3.4)'),
  @('F20','새로 생성할 달력의 연도. 사용 중인 연도는 B19에서 확인합니다.'),
  @('F22','초근 인정 시간대(400·2000처럼 단축 입력 가능). 실제 출퇴근시간은 월별 시트에 입력합니다.'),
  @('E25','분기·현업·초과기준 (B8:B15)'),
  @('F25','B8·B9 분기상한(자체 관리용). B12 예=현업, 아니오=비현업(정액 10h). B13·B14는 평일 오전/오후 초과 기준시각이며, B15 체크 시(기본) 현업은 급량, 비현업은 초근·급량을 B13-1분(07:59)·B14+1분(19:01) 기준으로 계산합니다(정규근무 09:00~18:00 기준).'),
  @('F28','06:00·20:00처럼 입력하거나 600·0830·1930처럼 숫자 3~4자리로 단축 입력하면 자동 변환됩니다(00:00~23:59, 자정 이후 익일 퇴근 미지원).'),
  @('E29','E 추가제외'),
  @('F29','평일 기본 1시간 공제는 자동 적용되므로 평소에는 비워 둡니다. 평일 추가 외출(30→00:30)이나 휴일 식사(100→01:00)가 있을 때만 입력하세요. Delete로 지울 수 있습니다.'),
  @('E30','F 초근 / G, H 급량 / I 조정'),
  @('F30','F·G·H는 자동 계산됩니다. 식사 제외·구내식당 등으로 당일 급량만 제외할 때 I열(급량조정)에서 평일은 오전제외·오후제외·모두제외, 휴일은 모두제외를 선택하세요.'),
  @('E31','J 비고'),
  @('F31','필요한 메모만 입력합니다. 인사랑 가져오기 실행 시에도 기존 비고는 유지됩니다.'),
  @('E32','K 급량사용 / L 사용금액'),
  @('F32','급량 시트에 등록된 사용처를 먼저 선택하고 실제 지출액을 원 단위 정수로 입력합니다.'),
  @('E34','평일 초근: 평일 기본 1시간 공제는 자동 차감되며 E열 추가제외가 있으면 함께 뺍니다. 현업(B12 예)은 08:01~08:59 조기출근도 포함해 정규 9시간+기본 1시간(총 10시간)과 추가제외를 뺍니다. 비현업(아니오)은 오전 1시간 이상(B13 기준, B15 체크 시 1분 전 이하)이면 오후 합산, 미달 시 오후 1시간 이상(B14 기준, B15 체크 시 1분 후 이상)만 계산해 기본 1시간과 추가제외를 빼며 월 인정초근에 기본 정액분 10시간을 더합니다.'),
  @('E35','평일 급량: B15 체크 시(기본) 오전 B13-1분(07:59)까지 출근·오후 B14+1분(19:01)부터 퇴근, 해제 시 B13(08:00)·B14(19:00) 정시 기준으로 각 1개가 인정됩니다. 식사 제외 등 예외 날은 I열 급량조정에서 개별 제외할 수 있으며 출근 또는 퇴근만 입력해도 해당 급량은 계산됩니다.'),
  @('E36','휴일근무수당 예: 09:00~18:00 전체 근무 기준이며 늦은 출근·이른 퇴근 입력값은 09:00·18:00으로 보정·경고하고 출퇴근 모두 입력 시 휴근 1일(초근·급량 0)로 집계합니다. 아니오: 기본 1시간 공제 없이 추가제외(E열)만 차감해 휴일 초근·급량을 계산하며 비현업은 1시간 미만 초근 제외, 차감 후 1시간 이상이면 급량 1개(G열, 제외 시 I열 모두제외)입니다.'),
  @('H38','추가제외'),
  @('E44','하단 인정초근은 일일초과 합계이며, 비현업(B12 아니오)은 월 15일 이상 출근 전제로 기본 정액분 10:00이 자동 합산됩니다(빈 달도 10:00·분기 30:00 표시, 15일 미만·휴직 별도 확인). 실제 지급 시 월 합계의 1시간 미만 분 단위는 절사됩니다.'),
  @('E50','사용할 때마다 해당 월 K열에서 사용처를 선택하고 L열에 금액을 입력하세요. 급량 시트 O열 사용액과 P열 잔여액을 확인합니다. 예: 신청 50,000원, 사용 7,000원이면 잔여 43,000원(이월금 없음).'),
  @('E53','기존 파일을 별도로 저장하고 B1에 새 연도를 입력한 뒤 재생성을 누르세요. B1만 바꾸면 기존 B19 연도의 달력과 기록이 유지됩니다. 연도를 유지하려면 F3:F16 또는 G3:G16을 B2에 붙여넣으세요.'),
  @('E54','재생성 경고에서 예를 누르면 모든 월의 출퇴근·추가제외·급량조정·비고·급량 사용 및 장부 금액·비고가 초기화됩니다. 휴일 구분은 기본값으로 복원되고 사용처와 B2:B15 설정은 유지됩니다. 아니오는 기존 기록을 유지합니다.'),
  @('E57','입력 오류 창이 뜨면 안내에 따라 다시 입력하세요. 값 삭제는 Delete, 실행취소·다시실행은 Ctrl+Z·Ctrl+Y를 사용합니다. 월별 날짜 정렬, 행 삽입·삭제, 잘라내기, 수식 변경은 하지 않습니다.'),
  @('E59','8. 인사랑 가져오기'),
  @('E60','설정 시트 C2:C3의 인사랑 가져오기 버튼으로 초과근무목록(.xls/.xlsx)을 선택하면 확인·정산(결재진행·완료·처리) 건의 변경 내역 전체와 시차·유연근무 감지 경고를 미리보기로 보여준 뒤 확인 시 B·C·D·E(환산분)를 반영합니다(급량조정·비고·급량사용 유지, Ctrl+Z로 원복 가능).')
 )
 foreach($entry in $guideUpdates){SetText $s $entry[0] $entry[1]}
 # Update example table H39:H42 (shifted +3 rows from H36:H39)
 $s.Range('H39').ClearContents()|Out-Null
 $s.Range('H40').Value2=(30/1440)
 $s.Range('H41:H42').ClearContents()|Out-Null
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
 # Freeze row 1 header on 급량 and 1월~12월 (keep 설정 unfrozen; pure state="frozen")
 $wb.Activate()
 foreach($fName in (@('급량') + (1..12 | ForEach-Object {"${_}월"}))){
  $fsh=$wb.Worksheets.Item($fName)
  $fsh.Activate()
  $xl.ActiveWindow.FreezePanes=$false
  $xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
  $fsh.Range('A2').Select()|Out-Null
  $xl.ActiveWindow.FreezePanes=$true
 }
 $s.Activate()
 $xl.ActiveWindow.FreezePanes=$false
 $s.Range('B1').Select()|Out-Null;$xl.ActiveWindow.ScrollRow=1;$xl.ActiveWindow.ScrollColumn=1
 $wb.Save();$wb.Close($false);$wb=$null
}catch{Write-Host $_.InvocationInfo.PositionMessage;Write-Host $_.ScriptStackTrace;throw}finally{if($probe){$probe.Close($false)};if($wb){$wb.Close($false)};$xl.Quit();[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl);[GC]::Collect();[GC]::WaitForPendingFinalizers()}

# Sanitize public-repo OOXML metadata (remove local x15ac:absPath & personal lastModifiedBy)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8NoBom=[Text.UTF8Encoding]::new($false)
$zip=[IO.Compression.ZipFile]::Open((Resolve-Path -LiteralPath $Workbook).Path,[IO.Compression.ZipArchiveMode]::Update)
try{
 $coreEntry=$zip.GetEntry('docProps/core.xml')
 if($null -ne $coreEntry){
  $sr=[IO.StreamReader]::new($coreEntry.Open(),[Text.Encoding]::UTF8);$coreXml=$sr.ReadToEnd();$sr.Dispose()
  $coreXml=[regex]::Replace($coreXml,'<cp:lastModifiedBy>.*?</cp:lastModifiedBy>','<cp:lastModifiedBy>user</cp:lastModifiedBy>',[Text.RegularExpressions.RegexOptions]::Singleline)
  $coreEntry.Delete()
  $newCore=$zip.CreateEntry('docProps/core.xml',[IO.Compression.CompressionLevel]::Optimal)
  $sw=[IO.StreamWriter]::new($newCore.Open(),$utf8NoBom);$sw.Write($coreXml);$sw.Dispose()
 }
 $wbEntry=$zip.GetEntry('xl/workbook.xml')
 if($null -ne $wbEntry){
  $sr=[IO.StreamReader]::new($wbEntry.Open(),[Text.Encoding]::UTF8);$wbXml=$sr.ReadToEnd();$sr.Dispose()
  $wbXml=[regex]::Replace($wbXml,'<mc:AlternateContent[^>]*>\s*<mc:Choice\s+Requires="x15">\s*<x15ac:absPath\b[^>]*/>\s*</mc:Choice>\s*</mc:AlternateContent>','',[Text.RegularExpressions.RegexOptions]::Singleline)
  $wbEntry.Delete()
  $newWb=$zip.CreateEntry('xl/workbook.xml',[IO.Compression.CompressionLevel]::Optimal)
  $sw=[IO.StreamWriter]::new($newWb.Open(),$utf8NoBom);$sw.Write($wbXml);$sw.Dispose()
 }
}finally{$zip.Dispose()}
Write-Host "BUILT_V34 $((Get-FileHash -LiteralPath $Workbook).Hash) SIZE $((Get-Item -LiteralPath $Workbook).Length)"
