param(
  [string]$Path = 'C:\Users\johnsong\AppData\Local\KiroBuild\out\Rail\East Rail 26-27 Baseline.xlsm',
  [string]$Out  = 'C:\Users\johnsong\AppData\Local\KiroBuild\diag_constraints.txt'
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
  function NameRT($n){
    $r=''
    try { $r=[string]$wb.Names.Item($n).RefersTo } catch {}
    if(-not $r){ try { $r=[string]$ws.Names.Item($n).RefersTo } catch {} }
    return $r
  }
  $num = 0
  try { $num = [int]([string](NameRT 'solver_num')).TrimStart('=') } catch {}
  L("solver_num=$num")
  for($k=1;$k -le [Math]::Max($num,10);$k++){
    $lhs = NameRT ("solver_lhs$k")
    $rel = NameRT ("solver_rel$k")
    $rhs = NameRT ("solver_rhs$k")
    if(-not $lhs){ continue }
    # first-cell formula of lhs
    $f=''
    try {
      $a = $lhs.TrimStart('=')
      if($a -match '!'){ $a = $a.Split('!')[1] }
      $rng = $ws.Range($a)
      $f = [string]$rng.Cells(1,1).Formula
      $dims = "" + $rng.Rows.Count + "x" + $rng.Columns.Count
    } catch { $dims='?' }
    L("c$k rel=$($rel.TrimStart('=')) dims=$dims lhs=$lhs rhs=$rhs")
    L("    f[1,1]=$f")
  }
  # dump some candidate demand input names
  foreach($n in @('Period1_p_Demand','Period1_p_demand','Demand','Period1_p_Dem')){
    $r = NameRT $n
    if($r){ L("name $n => $r") }
  }
  $wb.Close($false)
}
catch { L("FATAL: " + ($_ | Out-String)) }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
