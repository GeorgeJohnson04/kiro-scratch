param(
  [string]$SrcRoot = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models',
  [string]$Out = 'C:\Users\johnsong\AppData\Local\KiroBuild\verify_all.txt'
)
# Read-only cross-check: for each source model, does the OpenSolver solution SAVED in
# the file still satisfy the workbook's own solver_* constraints? 0 violations => the
# saved oldD4 is a valid optimum to compare against; many violations => oldD4 is stale.
$ErrorActionPreference='Stop'
$o = New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($Out,$o) }
$files = @(Get-ChildItem -Path $SrcRoot -Recurse -Filter *.xlsm | Where-Object { $_.Name -notlike 'MixedFormulator*' } | Sort-Object FullName)
L("checking " + $files.Count + " files")
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 1 } catch {}
function NewXl(){ $x=New-Object -ComObject Excel.Application; $x.Visible=$false;$x.DisplayAlerts=$false;$x.AskToUpdateLinks=$false;$x.EnableEvents=$false; try{$x.AutomationSecurity=1}catch{}; return $x }
$n=0
foreach($f in $files){
  $n++
  $region = Split-Path (Split-Path $f.FullName -Parent) -Leaf
  $wb=$null
  try {
    try { $null=$xl.Version } catch { $xl=NewXl }
    $wb = $xl.Workbooks.Open($f.FullName,0,$true)
    $ws = $wb.Worksheets.Item('ModelBase')
    $d4 = [double]$ws.Range('D4').Value2
    function NameRT($nm){ $r=''; try{$r=[string]$wb.Names.Item($nm).RefersTo}catch{}; if(-not $r){try{$r=[string]$ws.Names.Item($nm).RefersTo}catch{}}; return $r }
    function A1($s){ $a=$s.TrimStart('='); if($a -match '!'){ $a=$a.Split('!')[1] }; return $a }
    $num=10; try { $num=[int]((NameRT 'solver_num').TrimStart('=')) } catch {}
    $tot=0; $mx=0.0
    for($k=1;$k -le $num;$k++){
      $lhs=NameRT "solver_lhs$k"; if(-not $lhs){ continue }
      $rel=[int]((NameRT "solver_rel$k").TrimStart('='))
      $rhs=NameRT "solver_rhs$k"
      $lr=$ws.Range((A1 $lhs)); $lv=$lr.Value2
      $isR = ($rhs -match '!'); if($isR){ $rv=$ws.Range((A1 $rhs)).Value2 } else { $rc=[double]($rhs.TrimStart('=')) }
      $nr=$lr.Rows.Count; $nc=$lr.Columns.Count
      for($i=1;$i -le $nr;$i++){ for($j=1;$j -le $nc;$j++){
        $vv = if($nr -eq 1 -and $nc -eq 1){$lv}else{$lv[$i,$j]}; $Lx=0.0; if($vv -is [double]){$Lx=$vv}
        if($isR){ $rr= if($nr -eq 1 -and $nc -eq 1){$rv}else{$rv[$i,$j]}; $Rx=0.0; if($rr -is [double]){$Rx=$rr} } else { $Rx=$rc }
        $tol=0.5+0.00001*([math]::Abs($Lx)+[math]::Abs($Rx)); $vl=0.0
        switch($rel){1{$vl=$Lx-$Rx}2{$vl=[math]::Abs($Lx-$Rx)}3{$vl=$Rx-$Lx}}
        if($vl -gt $tol){ $tot++; if($vl -gt $mx){$mx=$vl} }
      } }
    }
    $flag = if($tot -eq 0){'SAVED-FEASIBLE'}else{'stale'}
    L(("[{0}/{1}] {2}\{3} | D4={4} | savedViol={5} maxViol={6} | {7}" -f $n,$files.Count,$region,$f.Name,$d4.ToString('N2'),$tot,[math]::Round($mx,1),$flag))
    $wb.Close($false)
  }
  catch {
    L(("[{0}/{1}] {2}\{3} | ERROR {4}" -f $n,$files.Count,$region,$f.Name,$_.Exception.Message.Split("`n")[0]))
    try { if($wb){$wb.Close($false)} } catch {}
    try { $xl.Quit() } catch {}; $xl=NewXl
  }
}
try { $xl.Quit() } catch {}
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L("DONE")
