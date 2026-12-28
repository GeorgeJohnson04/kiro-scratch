param(
  [string]$Path = 'C:\Users\johnsong\AppData\Local\KiroBuild\out\Rail\East Rail 26-27 Baseline.xlsm',
  [string]$Out  = 'C:\Users\johnsong\AppData\Local\KiroBuild\diag_eastrail.txt'
)
$ErrorActionPreference='Stop'
$o = New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($Out,$o) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 1 } catch {}
$wb=$null
try {
  $wb = $xl.Workbooks.Open($Path,0,$false)
  $ws = $wb.Worksheets.Item('ModelBase')
  function CF($a){ $c=$ws.Range($a); if($c.HasFormula){ return 'F{'+[string]$c.Formula+'}' } else { return "'"+[string]$c.Value2+"'" } }
  L("=== demand cell D139 and neighbors (original) ===")
  foreach($a in @('D139','E139','D140','C139','D138','O158','D158')){ L("$a = " + (CF $a)) }
  # demand input region D139:O158 sum
  $dem = $ws.Range('D139:O158').Value2
  $sd=0.0; for($i=1;$i -le 20;$i++){ for($j=1;$j -le 12;$j++){ $v=$dem[$i,$j]; if($v -is [double]){ $sd+=$v } } }
  L("SUM(D139:O158) original = $sd")
  # dembal region D981:O1000 sum (original, with saved solution)
  $db = $ws.Range('D981:O1000').Value2
  $sb=0.0; for($i=1;$i -le 20;$i++){ for($j=1;$j -le 12;$j++){ $v=$db[$i,$j]; if($v -is [double]){ $sb+=$v } } }
  L("SUM(D981:O1000) original = $sb")

  # now zero the six adjustable blocks (cell-by-cell to reach hidden), recalc, re-read
  $xl.Calculation = -4135  # manual
  foreach($blk in @('D617:W976','R73:AC102','D584:O613','R584:AC613','AF584:AQ603','AT584:BE603')){
    $ws.Range($blk).Value2 = 0
  }
  $xl.Calculate()
  $db2 = $ws.Range('D981:O1000').Value2
  $sb2=0.0; for($i=1;$i -le 20;$i++){ for($j=1;$j -le 12;$j++){ $v=$db2[$i,$j]; if($v -is [double]){ $sb2+=$v } } }
  L("SUM(D981:O1000) after zero+recalc = $sb2  (demand = -this)")
  L("D139 after zero = " + (CF 'D139'))
  L("D981 after zero = " + (CF 'D981'))
  $wb.Close($false)
}
catch { L("FATAL: " + ($_ | Out-String)) }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
