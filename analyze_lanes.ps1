param([string[]]$Models = @(
  'C:\Users\johnsong\AppData\Local\KiroBuild\models\AK_B.txt',
  'C:\Users\johnsong\AppData\Local\KiroBuild\models\Carolinas_B.txt',
  'C:\Users\johnsong\AppData\Local\KiroBuild\models\NE_W.txt'
))
$inv=[System.Globalization.CultureInfo]::InvariantCulture
foreach($m in $Models){
  if(-not (Test-Path $m)){ Write-Output "MISSING $m"; continue }
  $D=@{}
  $N=0;$M2=0;$P=0
  foreach($line in [System.IO.File]::ReadAllLines($m)){
    $sp=$line.Split(' ',[StringSplitOptions]::RemoveEmptyEntries)
    if($sp.Length -eq 0){continue}
    if($sp[0] -eq 'N'){$N=[int]$sp[1];continue}
    if($sp[0] -eq 'M'){$M2=[int]$sp[1];continue}
    if($sp[0] -eq 'P'){$P=[int]$sp[1];continue}
    $arr=New-Object 'double[]' ($sp.Length-1)
    for($i=1;$i -lt $sp.Length;$i++){ $arr[$i-1]=[double]::Parse($sp[$i],$inv) }
    $D[$sp[0]]=$arr
  }
  $trans=$D['TRANS']; $shipMax=$D['SHIPMAX']; $shipMin=$D['SHIPMIN']; $demand=$D['DEMAND']
  $PN=$P*$N
  $z_openCnt=0; $z_closedCnt=0; $pos_openCnt=0; $k1000=0; $posOpenMinFreight=1e18; $posOpenMaxFreight=-1e18
  $totLanes=$PN*$M2
  for($k=0;$k -lt $totLanes;$k++){
    $t=$trans[$k]; $smax=$shipMax[$k]
    if($t -le 0){ if($smax -gt 0){$z_openCnt++}else{$z_closedCnt++} }
    else { if($smax -gt 0){$pos_openCnt++; if($t -lt $posOpenMinFreight){$posOpenMinFreight=$t}; if($t -gt $posOpenMaxFreight){$posOpenMaxFreight=$t}} ; if($t -ge 999.9 -and $t -le 1000.1){$k1000++} }
  }
  # feasibility if we CLOSE zero-freight lanes: for each period+demand, is there enough positive-freight open capacity?
  $totDem=0.0; foreach($x in $demand){$totDem+=$x}
  # per (period, demand) demand vs positive-freight capacity into that demand
  $tightCols=0
  for($p=0;$p -lt $P;$p++){
    for($j=0;$j -lt $M2;$j++){
      $dem=$demand[$p*$M2+$j]
      if($dem -le 0){continue}
      $capPos=0.0
      for($i=0;$i -lt $N;$i++){
        $k=($p*$N+$i)*$M2+$j
        if($trans[$k] -gt 0 -and $shipMax[$k] -gt 0){ $capPos += $shipMax[$k] }
      }
      if($capPos -lt $dem - 1e-6){ $tightCols++ }
    }
  }
  Write-Output ("=== {0}  N={1} M={2} P={3} ===" -f (Split-Path $m -Leaf),$N,$M2,$P)
  Write-Output ("  lanes total(P*N*M)={0}" -f $totLanes)
  Write-Output ("  zeroFreight & OPEN(shipMax>0)  = {0}   <-- these get CLOSED by the new rule" -f $z_openCnt)
  Write-Output ("  zeroFreight & already closed   = {0}" -f $z_closedCnt)
  Write-Output ("  posFreight & open              = {0}  (freight range [{1:N2},{2:N2}])" -f $pos_openCnt, $posOpenMinFreight, $posOpenMaxFreight)
  Write-Output ("  lanes at ~1000                 = {0}" -f $k1000)
  Write-Output ("  (period,demand) cells where pos-freight capacity < demand after closing 0-lanes = {0}" -f $tightCols)
}
