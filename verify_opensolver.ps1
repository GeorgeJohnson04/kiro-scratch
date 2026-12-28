param(
  [string]$Path,
  [string]$Out = 'C:\Users\johnsong\AppData\Local\KiroBuild\verify_os.txt'
)
# Read-only: evaluates whether the OpenSolver solution SAVED in the file satisfies
# the workbook's own solver_* constraints, WITHOUT running any solver.
$ErrorActionPreference='Stop'
$o = New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($Out,$o) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 1 } catch {}
$wb=$null
try {
  $wb = $xl.Workbooks.Open($Path,0,$true)   # read-only
  $ws = $wb.Worksheets.Item('ModelBase')
  L("file: " + (Split-Path $Path -Leaf))
  L("saved D4 = " + ([double]$ws.Range('D4').Value2).ToString('N2'))
  function NameRT($n){ $r=''; try { $r=[string]$wb.Names.Item($n).RefersTo } catch {}; if(-not $r){ try { $r=[string]$ws.Names.Item($n).RefersTo } catch {} }; return $r }
  function A1($s){ $a=$s.TrimStart('='); if($a -match '!'){ $a=$a.Split('!')[1] }; return $a }
  $num=10; try { $num=[int]((NameRT 'solver_num').TrimStart('=')) } catch {}
  $totalViol=0; $maxViol=0.0; $worst=''
  for($k=1;$k -le $num;$k++){
    $lhs = NameRT "solver_lhs$k"; if(-not $lhs){ continue }
    $rel = [int]((NameRT "solver_rel$k").TrimStart('='))
    $rhs = NameRT "solver_rhs$k"
    $lrng = $ws.Range((A1 $lhs))
    $lv = $lrng.Value2
    $isRange = ($rhs -match '!')
    if($isRange){ $rv = $ws.Range((A1 $rhs)).Value2 } else { $rconst = [double]($rhs.TrimStart('=')) }
    $nr = $lrng.Rows.Count; $nc = $lrng.Columns.Count
    for($i=1;$i -le $nr;$i++){
      for($j=1;$j -le $nc;$j++){
        $L = 0.0; $vv = if($nr -eq 1 -and $nc -eq 1){ $lv } else { $lv[$i,$j] }
        if($vv -is [double]){ $L = $vv }
        if($isRange){ $Rv=0.0; $rr = if($nr -eq 1 -and $nc -eq 1){ $rv } else { $rv[$i,$j] }; if($rr -is [double]){ $Rv=$rr } } else { $Rv=$rconst }
        $tol = 0.5 + 0.00001*([math]::Abs($L)+[math]::Abs($Rv))
        $viol = 0.0
        switch($rel){ 1 { $viol = $L - $Rv } 2 { $viol = [math]::Abs($L-$Rv) } 3 { $viol = $Rv - $L } }
        if($viol -gt $tol){ $totalViol++; if($viol -gt $maxViol){ $maxViol=$viol; $worst="c$k rel=$rel at($i,$j) L=$([math]::Round($L,2)) R=$([math]::Round($Rv,2))" } }
      }
    }
  }
  L("constraint violations in SAVED solution: $totalViol  maxViol=$([math]::Round($maxViol,3))")
  if($worst){ L("worst: $worst") }
  if($totalViol -eq 0){ L("=> OpenSolver's saved solution is FEASIBLE for current constraints") }
  else { L("=> OpenSolver's saved solution is INFEASIBLE now (inputs changed since it was solved => oldD4 is stale)") }
  $wb.Close($false)
}
catch { L("ERROR: " + ($_ | Out-String)) }
finally { if($null -ne $wb){ try{$wb.Close($false)}catch{} }; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
