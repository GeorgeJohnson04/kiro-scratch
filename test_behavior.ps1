$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\test_behavior.txt'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($out,$o) }
function ColL([int]$n){ $s=''; while($n -gt 0){ $m=($n-1)%26; $s=[char](65+$m)+$s; $n=[int][math]::Floor(($n-1)/26) }; return $s }
function ColNum([string]$s){ $n=0; foreach($ch in $s.ToCharArray()){ $n=$n*26 + ([int][char]$ch - 64) }; return $n }
function ParseRef([string]$s){
  if(-not $s){ return $null }
  $a=$s; if($a.Contains('!')){ $a=$a.Substring($a.LastIndexOf('!')+1) }
  $a=($a -replace '\$','')
  $parts=$a.Split(':')
  $m1=[regex]::Match($parts[0],'([A-Z]+)(\d+)'); if(-not $m1.Success){ return $null }
  $c1=ColNum $m1.Groups[1].Value; $r1=[int]$m1.Groups[2].Value
  if($parts.Count -gt 1){ $m2=[regex]::Match($parts[1],'([A-Z]+)(\d+)'); $c2=ColNum $m2.Groups[1].Value; $r2=[int]$m2.Groups[2].Value } else { $c2=$c1; $r2=$r1 }
  return @{ fc=$c1; fr=$r1; cols=($c2-$c1+1); rows=($r2-$r1+1) }
}
# feasible, small model -- use the KiroSolver-equipped deliverable (btn copy == what was copied back)
$src='C:\Users\johnsong\AppData\Local\KiroBuild\btn\Alaska 26-27 Baseline.xlsm'
$work='C:\Users\johnsong\AppData\Local\KiroBuild\test_alaska.xlsm'
Copy-Item $src $work -Force
L('RUNID ' + (Get-Date -Format 'HH:mm:ss') + '  file=' + (Split-Path $work -Leaf))
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($work,0,$false)
  $modes=@{ '-4105'='automatic'; '-4135'='manual'; '-4106'='semiautomatic' }
  $cm=[int]$xl.Calculation
  L('Application.Calculation on open = ' + $cm + '  (' + $modes[[string]$cm] + ')  [-4105=auto, -4135=manual]')
  $mb=$wb.Worksheets.Item('ModelBase')

  function RefStr($n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }

  # objective cell
  $optRef=RefStr 'solver_opt'; $opt=ParseRef $optRef
  L('solver_opt = ' + $optRef)
  # ship block = first area of solver_adj
  $adj=RefStr 'solver_adj'; $ship=ParseRef (($adj.TrimStart('=')).Split(',')[0])
  L('ship block (adj area 0) = ' + (ColL $ship.fc)+$ship.fr + ' rows=' + $ship.rows + ' cols=' + $ship.cols)
  # price + contract blocks
  $priceRef=RefStr 'Period1_p_Price'; $price=ParseRef $priceRef
  $contRef =RefStr 'Period1_p_Contract'; $cont=ParseRef $contRef
  L('Period1_p_Price = ' + $priceRef + '   Period1_p_Contract = ' + $contRef)

  function ObjVal(){ return [double]$mb.Cells($opt.fr,$opt.fc).Value2 }
  function ShipSum(){
    $v=$mb.Range((ColL $ship.fc)+$ship.fr+':'+(ColL ($ship.fc+$ship.cols-1))+($ship.fr+$ship.rows-1)).Value2
    $sum=0.0; $nz=0
    if($v){ for($r=1;$r -le $ship.rows;$r++){ for($c=1;$c -le $ship.cols;$c++){ $x=$v[$r,$c]; if($x -is [double]){ $sum+=$x; if([math]::Abs($x) -gt 1e-9){$nz++} } } } }
    return @($sum,$nz)
  }

  # price cell structure: formula or literal? show first 5 price cells
  L('--- price cells (is Premium-to-Hub a formula?) ---')
  for($i=0;$i -lt [math]::Min($price.rows,5);$i++){
    $r=$price.fr+$i; $c=$price.fc
    $cell=$mb.Cells($r,$c)
    L('  '+(ColL $c)+$r+'  value='+([string]$cell.Value2)+'  formula="'+([string]$cell.Formula)+'"  hasFormula='+$cell.HasFormula)
  }
  # dump the row of the first price cell across nearby columns to find Hub / Premium labels
  L('--- row '+$price.fr+' across cols A..S (look for Hub/Premium/Price columns) ---')
  for($c=1;$c -le 19;$c++){ $x=[string]$mb.Cells($price.fr,$c).Value2; if($x.Trim() -ne ''){ L('    '+(ColL $c)+$price.fr+'="'+$x+'"') } }
  L('--- header rows above price block (rows '+($price.fr-3)+'..'+($price.fr-1)+') cols A..S ---')
  for($rr=$price.fr-3;$rr -le $price.fr-1;$rr++){ for($c=1;$c -le 19;$c++){ $x=[string]$mb.Cells($rr,$c).Value2; if($x.Trim() -ne ''){ L('    '+(ColL $c)+$rr+'="'+$x+'"') } } }

  # SOLVE 1
  L('--- SOLVE 1 (baseline inputs) ---')
  $st1=[string]$xl.Run('KiroSolveSilent'); L('  status: '+$st1)
  $xl.Calculate()
  $obj1=ObjVal; $s1=ShipSum
  L('  objective cell = '+$obj1+'   shipSum='+$s1[0]+'  nonzeroCells='+$s1[1])

  # CHANGE INPUTS like a manager would: lower the PREMIUM (col AF, row 20) a lot, and raise CONTRACT (R7)
  $premCol = $price.fc + 28   # D(4) -> AF(32): Total Price = Hub(+14) + Premium(+28)
  $prem0 = $mb.Cells($price.fr,$premCol).Value2
  $price0 = $mb.Cells($price.fr,$price.fc).Value2
  $cont0 = $mb.Cells($cont.fr,$cont.fc).Value2
  L('--- CHANGE INPUTS (manager levers) ---')
  L('  before: premium '+(ColL $premCol)+$price.fr+'='+([string]$prem0)+'   TotalPrice '+(ColL $price.fc)+$price.fr+'='+([string]$price0)+'   contract '+(ColL $cont.fc)+$cont.fr+'='+([string]$cont0))
  $mb.Cells($price.fr,$premCol).Value2 = ([double]$prem0 - 3000)   # much cheaper premium -> supplier 1 attractive
  $mb.Cells($cont.fr,$cont.fc).Value2 = ([double]$cont0 + 500)      # more contracted volume available
  $xl.Calculate()
  $price1 = $mb.Cells($price.fr,$price.fc).Value2
  L('  after : premium set -3000 -> TotalPrice '+(ColL $price.fc)+$price.fr+' auto-recalculated to '+([string]$price1)+'  (proves premium feeds the price the solver reads)')
  L('  objective cell after input change, BEFORE re-solve = '+([string]$mb.Cells($opt.fr,$opt.fc).Value2)+'  (should match SOLVE 1 cost: allocations not re-optimized yet)')

  # SOLVE 2
  L('--- SOLVE 2 (after input change) ---')
  $st2=[string]$xl.Run('KiroSolveSilent'); L('  status: '+$st2)
  $xl.Calculate()
  $obj2=ObjVal; $s2=ShipSum
  L('  objective cell = '+$obj2+'   shipSum='+$s2[0]+'  nonzeroCells='+$s2[1])

  L('--- RESULT ---')
  L('  cost changed on re-solve: ' + ($obj1 -ne $obj2) + '   ('+$obj1+' -> '+$obj2+')')
  L('  allocations changed on re-solve: ' + (($s1[0] -ne $s2[0]) -or ($s1[1] -ne $s2[1])))

  $wb.Close($false)
}
catch{ L('ERR: '+($_|Out-String)); if($wb){try{$wb.Close($false)}catch{}} }
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
