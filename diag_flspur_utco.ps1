$ErrorActionPreference='Stop'
$Out='C:\Users\johnsong\AppData\Local\KiroBuild\diag_flspur_utco.txt'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($Out,$o) }
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
function NameRT($wb,$ws,$n){ $r=''; try{$r=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $r){try{$r=[string]$ws.Names.Item($n).RefersTo}catch{}}; return $r }
function A1($s){ $a=$s.TrimStart('='); if($a -match '!'){ $a=$a.Split('!')[1] }; return $a }

# ---- FL Spur Working: count blank (closed) freight cells across all period trans matrices ----
$fl='c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\Southeast\FL Spur 26-27 Working.xlsm'
$wb=$xl.Workbooks.Open($fl,0,$true); $ws=$wb.Worksheets.Item('ModelBase')
L("=== FL Spur Working ===")
$blank=0;$zero=0;$pos=0;$big=0;$tot=0
for($p=1;$p -le 20;$p++){
  $rt=NameRT $wb $ws ("Period"+$p+"_p_Trans_Cost"); if(-not $rt){ if($p -eq 1){ $rt=NameRT $wb $ws 'Period1_p_Trans_Cost' } else { break } }
  if(-not $rt){ break }
  $rng=$ws.Range((A1 $rt)); $v=$rng.Value2; $nr=$rng.Rows.Count;$nc=$rng.Columns.Count
  for($i=1;$i -le $nr;$i++){ for($j=1;$j -le $nc;$j++){
    $c= if($nr -eq 1 -and $nc -eq 1){$v}else{$v[$i,$j]}; $tot++
    if($c -is [double]){ if($c -eq 0){$zero++} elseif($c -ge 900){$big++} else {$pos++} } else { $blank++ }
  } }
}
L("trans cells total=$tot blank(closed)=$blank zero=$zero positive=$pos big(>=900)=$big")
$wb.Close($false)

# ---- UT-CO Working: dump c4 (percMin) and c5 (percMax) RHS for supply row 6 across periods ----
$uc='c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\Rockies\UT-CO 26-27 Working.xlsm'
$wb=$xl.Workbooks.Open($uc,0,$true); $ws=$wb.Worksheets.Item('ModelBase')
L(""); L("=== UT-CO Working: perc bounds for supply row 6 (i=5) ===")
# find c4 (rel3) and c5 (rel1) RHS on the perc block
$num=10; try{$num=[int]((NameRT $wb $ws 'solver_num').TrimStart('='))}catch{}
$percLhs=(A1 (NameRT $wb $ws 'solver_lhs4'))
$minRhs='';$maxRhs=''
for($k=1;$k -le $num;$k++){
  $lhs=NameRT $wb $ws "solver_lhs$k"; if(-not $lhs){continue}
  $rel=[int]((NameRT $wb $ws "solver_rel$k").TrimStart('='))
  $rhs=NameRT $wb $ws "solver_rhs$k"
  if((A1 $lhs) -eq $percLhs){ if($rel -eq 3){$minRhs=(A1 $rhs)} elseif($rel -eq 1){$maxRhs=(A1 $rhs)} }
}
L("perc block=$percLhs  minRHS=$minRhs  maxRHS=$maxRhs")
$mn=$ws.Range($minRhs).Value2; $mx=$ws.Range($maxRhs).Value2
for($col=1;$col -le 12;$col++){
  $vn=$mn[6,$col]; $vx=$mx[6,$col]
  L(("period {0}: percMin={1} percMax={2} {3}" -f $col,$vn,$vx, $(if([double]$vn -gt [double]$vx){'<-- MIN>MAX contradiction'}else{''})))
}
$wb.Close($false)
$xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L("DONE")
