param([Parameter(Mandatory)][string]$src)
$ErrorActionPreference='Stop'
$digest='b480185e63e43249ad3b717de0dabd9b1396ea82cdf43a77e7fa04a8200b27b3'
if((Get-FileHash -LiteralPath $src).Hash -ine $digest){throw 'Unexpected source'}
$xl=$null;$wb=$null
function Set-Value($sh,[string]$ref,$value){
  if($value -is [string]){$sh.Range($ref).Value2=[string]$value}
  else{$sh.Range($ref).Value2=[double]$value}
}
function Report([string]$case,$sh,[string[]]$refs){
  $props=[ordered]@{}
  foreach($a in $refs){$r=$sh.Range($a);$props[$a]=@{value=$r.Value2;text=[string]$r.Text}}
  Write-Host ('AUDIT_CASE '+$case+' '+($props|ConvertTo-Json -Depth 4 -Compress))
}
try {
  $xl=New-Object -ComObject Excel.Application
  $xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AutomationSecurity=1
  $wb=$xl.Workbooks.Open($src,0,$true)
  $cfg=$wb.Worksheets.Item('설정')
  $jan=$wb.Worksheets.Item('1월');$feb=$wb.Worksheets.Item('2월');$mar=$wb.Worksheets.Item('3월');$ledger=$wb.Worksheets.Item('급량')
  Write-Host ('AUDIT_INITIAL '+$jan.Range('F33').Text+' '+$jan.Range('H33').Text+' '+$mar.Range('M5').Text+' '+$mar.Range('M13').Text)
  # Isolate each case in memory; source is read-only and never saved.
  for($m=1;$m -le 12;$m++){
    $s=$wb.Worksheets.Item(("{0}월" -f $m))
    $last=if($m -eq 2){30}elseif($m -in 4,6,9,11){31}else{32}
    $s.Range("C2:D$last").ClearContents()
    $s.Range("J2:K$last").ClearContents()
  }
  Set-Value $cfg 'B1' 2026;Set-Value $cfg 'B2' 8;Set-Value $cfg 'B6' '예'
  Set-Value $feb 'C30' (7/24);Set-Value $feb 'D30' (20/24);$xl.CalculateFullRebuild()
  Report 'nonleap_missing_date_blank_day' $feb @('A30','B30','F30','G30','H30','H31')
  Set-Value $feb 'B30' '평일';$xl.CalculateFullRebuild()
  Report 'nonleap_missing_date_selected_day' $feb @('A30','F30','G30','H30','F31','H31')
  $feb.Range('C30:D30').ClearContents();$feb.Range('B30').ClearContents()
  Set-Value $jan 'B2' '휴일';Set-Value $cfg 'B2' 4
  Set-Value $jan 'C2' (8.5/24);Set-Value $jan 'D2' (9.75/24);$xl.CalculateFullRebuild()
  Report 'holiday_four_hour_cap_morning' $jan @('C2','D2','E2','F2','G2')
  Set-Value $jan 'C2' (17/24);Set-Value $jan 'D2' (18.5/24);$xl.CalculateFullRebuild()
  Report 'holiday_four_hour_cap_evening' $jan @('C2','D2','E2','F2','G2')
  Set-Value $cfg 'B2' 8;Set-Value $jan 'B2' '평일';Set-Value $jan 'C2' (7/24);Set-Value $jan 'D2' (6/24);$xl.CalculateFullRebuild()
  Report 'inverted_times' $jan @('C2','D2','F2','G2','H2')
  Set-Value $jan 'C2' 'abc';Set-Value $jan 'D2' (20/24);$xl.CalculateFullRebuild()
  Report 'nonnumeric_arrival' $jan @('C2','D2','F2','G2','H2')
  Set-Value $jan 'C2' (7/24);Set-Value $jan 'D2' 'abc';$xl.CalculateFullRebuild()
  Report 'nonnumeric_departure' $jan @('C2','D2','F2','G2','H2')
  Set-Value $jan 'D2' (20/24);Set-Value $jan 'E2' (-1/24);$xl.CalculateFullRebuild()
  Report 'negative_exclusion' $jan @('C2','D2','E2','F2')
  Set-Value $jan 'E2' 'abc';$xl.CalculateFullRebuild()
  Report 'nonnumeric_exclusion' $jan @('E2','F2','F33','M2')
  Set-Value $jan 'E2' (1/24);$jan.Range('B2').ClearContents();$xl.CalculateFullRebuild()
  Report 'blank_day_type' $jan @('B2','F2','G2','H2')
  Set-Value $jan 'B2' '평일';$jan.Range('D2').ClearContents();$xl.CalculateFullRebuild()
  Report 'arrival_only' $jan @('C2','D2','F2','G2','H2')
  Set-Value $jan 'D2' (20/24)
  # Check fractional counts and typo/deletion behavior on all three months.
  foreach($s in @($jan,$feb,$mar)){
    Set-Value $s 'B2:B26' '평일'
    Set-Value $s 'C2:C26' (7/24)
    Set-Value $s 'D2:D26' (20/24)
  }
  Set-Value $cfg 'B7' 20.5;Set-Value $cfg 'B10' '아니오';$xl.CalculateFullRebuild()
  Report 'fractional_meal_cap' $jan @('H33','H34','H35')
  Set-Value $cfg 'B7' 25;Set-Value $cfg 'B9' 60;Set-Value $cfg 'B10' '예';Set-Value $cfg 'B11' '예';$xl.CalculateFullRebuild()
  Report 'both_switches_valid' $mar @('M5','M7','M8','M13','M15','M16')
  $cfg.Range('B10').ClearContents();Set-Value $cfg 'B11' 'typo';$xl.CalculateFullRebuild()
  Report 'missing_and_invalid_switch' $mar @('M1','M5','M8','M9','M13','M16')
  Set-Value $cfg 'B10' '아니오';Set-Value $cfg 'B11' '아니오';Set-Value $cfg 'B7' 20
  # Meal ledger input boundaries, duplicate labels, wildcard matching, numeric text.
  Set-Value $ledger 'A2' 'AUDIT_VENDOR_A';Set-Value $ledger 'A3' 'AUDIT_VENDOR_A'
  Set-Value $jan 'J2' 'AUDIT_VENDOR_A';Set-Value $jan 'K2' 10000;$xl.CalculateFullRebuild()
  Report 'duplicate_vendor_double_display' $ledger @('O2','O3','P2','P3')
  Set-Value $ledger 'A2' 'AUDIT*';Set-Value $ledger 'A3' 'AUDIT_VENDOR_B'
  Set-Value $jan 'J2' 'AUDIT_VENDOR_B';$xl.CalculateFullRebuild()
  Report 'wildcard_vendor' $ledger @('O2','O3')
  Set-Value $ledger 'A31' 'AUDIT_VENDOR_31';Set-Value $ledger 'B31' 30000
  Set-Value $jan 'J2' 'AUDIT_VENDOR_31';$xl.CalculateFullRebuild()
  Report 'ledger_beyond_row_30' $ledger @('B31','O31','P31')
  Write-Host ('AUDIT_LEDGER_ROW31_DV '+[string]$jan.Range('J2').Validation.Formula1+' formulas='+[string]$ledger.Range('O31:P31').HasFormula)
  Set-Value $ledger 'A2' 'AUDIT_VENDOR_A';Set-Value $jan 'J2' 'AUDIT_VENDOR_A';Set-Value $jan 'K2' 10000
  $xl.CalculateFullRebuild();Report 'before_rename' $ledger @('O2')
  Set-Value $ledger 'A2' 'AUDIT_RENAMED';$xl.CalculateFullRebuild();Report 'after_rename' $ledger @('O2')
  Set-Value $cfg 'B1' 2028;$xl.Run("'"+$wb.Name+"'!RegenerateAllMonthB")|Out-Null;$xl.CalculateFullRebuild()
  Report 'regeneration_keeps_previous_time_inputs' $jan @('A2','B2','C2','D2')
  $wb.Close($false);$wb=$null
} finally {
  if($wb){try{$wb.Close($false)}catch{}}
  if($xl){try{$xl.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)}
}
if((Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash -ine $digest){throw 'source bytes changed'}
Write-Host 'READ_ONLY_AUDIT_SOURCE_UNCHANGED'
