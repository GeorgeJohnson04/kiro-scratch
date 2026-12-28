param(
  [string]$Path = 'C:\Users\johnsong\AppData\Local\KiroBuild\Rockies\MT-WY 26-27 Working.xlsm',
  [string]$ModelOut = 'C:\Users\johnsong\AppData\Local\KiroBuild\models\model.txt',
  [string]$Summary = 'C:\Users\johnsong\AppData\Local\KiroBuild\models\summary.txt'
)
$ErrorActionPreference = 'Stop'
$inv = [System.Globalization.CultureInfo]::InvariantCulture
function N([object]$v){ if($null -eq $v){return 0.0}; if($v -is [double]){return $v}; if($v -is [bool]){return 0.0}; $d=0.0; if([double]::TryParse([string]$v,[ref]$d)){return $d}; return 0.0 }
function Fmt([double]$d){ return $d.ToString('R',$inv) }
function ColIdx([string]$letters){ $num=0; foreach($ch in $letters.ToUpper().ToCharArray()){ $num = $num*26 + ([int][char]$ch - 64) }; return $num }

# Read an Excel Value2 (scalar / rank-1 / rank-2 any base) into a FLAT 0-based double[] of length rows*cols, row-major.
function ToFlat($v,[int]$rows,[int]$cols){
  $len=$rows*$cols
  $out=New-Object 'double[]' $len
  if($null -eq $v){ return ,$out }
  if($v -isnot [System.Array]){ $d=(N $v); for($z=0;$z -lt $len;$z++){$out[$z]=$d}; return ,$out }
  if($v.Rank -eq 1){
    $lo=$v.GetLowerBound(0); $ln=$v.GetUpperBound(0)-$lo+1
    for($z=0;$z -lt $ln -and $z -lt $len;$z++){ $out[$z]=(N $v.GetValue($lo+$z)) }
    return ,$out
  }
  $r0=$v.GetLowerBound(0); $c0=$v.GetLowerBound(1)
  $rr=$v.GetUpperBound(0)-$r0+1; $cc=$v.GetUpperBound(1)-$c0+1
  for($r=0;$r -lt $rows -and $r -lt $rr;$r++){ for($c=0;$c -lt $cols -and $c -lt $cc;$c++){ $out[$r*$cols+$c]=(N $v.GetValue($r0+$r,$c0+$c)) } }
  return ,$out
}

function ParseRng([string]$refersTo){
  if($null -eq $refersTo){ return $null }
  $s = $refersTo.TrimStart('=')
  if($s -notmatch '!'){ return $null }
  $cell = $s.Substring($s.IndexOf('!')+1)
  $a1 = $cell
  $parts = $cell -split ':'
  $m1 = [regex]::Match($parts[0],'\$?([A-Za-z]{1,3})\$?(\d+)')
  $c1 = ColIdx $m1.Groups[1].Value; $r1 = [int]$m1.Groups[2].Value
  if($parts.Count -gt 1){ $m2=[regex]::Match($parts[1],'\$?([A-Za-z]{1,3})\$?(\d+)'); $c2=ColIdx $m2.Groups[1].Value; $r2=[int]$m2.Groups[2].Value } else { $c2=$c1; $r2=$r1 }
  return @{ rows=([Math]::Abs($r2-$r1)+1); cols=([Math]::Abs($c2-$c1)+1); a1=$a1 }
}

New-Item -ItemType Directory -Force -Path (Split-Path $ModelOut) | Out-Null
New-Item -ItemType Directory -Force -Path (Split-Path $Summary) | Out-Null
$lines = New-Object System.Collections.Generic.List[string]
$sum = New-Object System.Collections.Generic.List[string]
function Flush(){ [System.IO.File]::WriteAllLines($Summary, $sum) }
$sum.Add("STARTED " + (Get-Date).ToString('s') + " path=" + $Path); Flush

$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false; $xl.ScreenUpdating=$false
try { $xl.AutomationSecurity = 3 } catch {}
$wb = $null
try {
  $wb = $xl.Workbooks.Open($Path, 0, $false)
  $ws = $wb.Worksheets.Item('ModelBase')
  $sum.Add("opened ModelBase"); Flush

  function RT($name){ $res=$null; try { $res=$ws.Names.Item($name).RefersTo } catch {}; if($null -eq $res){ try { $res=$wb.Names.Item($name).RefersTo } catch {} }; return [string]$res }
  function Vals($a1){ return ,($ws.Range($a1).Value2) }

  $adjParts = ((RT 'solver_adj').TrimStart('=')) -split ','
  $A=@(); foreach($part in $adjParts){ $A += (ParseRng ("=" + $part)) }
  $ship=$A[0]; $perc=$A[1]; $swd=$A[2]; $sinj=$A[3]; $dwd=$A[4]; $dinj=$A[5]
  $Nn=$perc.rows; $Per=$perc.cols; $Mm=$ship.cols
  $PN=$Per*$Nn; $PM=$Per*$Mm
  $sum.Add("N=$Nn M=$Mm P=$Per ship=$($ship.rows)x$($ship.cols)"); Flush

  $num = [int]((RT 'solver_num').TrimStart('='))
  $roleLhs=@{}; $roleRhsA1=@{}; $roleRhsConst=@{}
  for($k=1;$k -le $num;$k++){
    $lhs = ParseRng (RT ("solver_lhs$k"))
    $rel = [int]((RT ("solver_rel$k")).TrimStart('='))
    $rhsRT = RT ("solver_rhs$k")
    $rhs = ParseRng $rhsRT
    $role=$null
    if($lhs.a1 -eq $perc.a1){ if($rel -eq 3){$role='percMin'}elseif($rel -eq 1){$role='percMax'} }
    elseif($lhs.a1 -eq $ship.a1){ if($rel -eq 3){$role='shipMin'}elseif($rel -eq 1){$role='shipMax'} }
    elseif($rel -eq 2){ if($lhs.cols -eq 1){$role='supBal'}else{$role='demBal'} }
    else { if($lhs.cols -eq 1){ if($rel -eq 1){$role='supInvMax'}else{$role='supInvMin'} } else { if($rel -eq 1){$role='demInvMax'}else{$role='demInvMin'} } }
    if($role){ $roleLhs[$role]=$lhs; if($null -ne $rhs){ $roleRhsA1[$role]=$rhs } else { $roleRhsConst[$role]=[double]($rhsRT.TrimStart('=')) } }
  }
  $sum.Add("roles: " + (($roleLhs.Keys | Sort-Object) -join ',')); Flush

  # ---- per-period inputs ----
  $contract=New-Object 'double[]' $PN; $price=New-Object 'double[]' $PN; $trans=New-Object 'double[]' ($PN*$Mm)
  for($p=1;$p -le $Per;$p++){
    $cP=ParseRng (RT ("Period$p`_p_Contract")); if($null -eq $cP){ $cP=ParseRng (RT 'Period1_p_Contract') }
    $pP=ParseRng (RT ("Period$p`_p_Price"));    if($null -eq $pP){ $pP=ParseRng (RT 'Period1_p_Price') }
    $tP=ParseRng (RT ("Period$p`_p_Trans_Cost"));if($null -eq $tP){ $tP=ParseRng (RT 'Period1_p_Trans_Cost') }
    $cf=ToFlat (Vals $cP.a1) $cP.rows $cP.cols
    $pf=ToFlat (Vals $pP.a1) $pP.rows $pP.cols
    $tf=ToFlat (Vals $tP.a1) $tP.rows $tP.cols
    $tNormal = ($tP.rows -eq $Nn)
    $base=($p-1)*$Nn
    for($i=0;$i -lt $Nn;$i++){
      $contract[$base+$i]=$cf[$i]
      $price[$base+$i]=$pf[$i]
      for($j=0;$j -lt $Mm;$j++){
        if($tNormal){ $trans[($base+$i)*$Mm+$j]=$tf[$i*$tP.cols+$j] } else { $trans[($base+$i)*$Mm+$j]=$tf[$j*$tP.cols+$i] }
      }
    }
  }
  $sum.Add("read per-period"); Flush

  # ---- bounds ----
  function BoundRaw($role){ if($roleRhsA1.ContainsKey($role)){ return ,($ws.Range($roleRhsA1[$role].a1).Value2) } else { return ,([double]$roleRhsConst[$role]) } }
  $pmF=ToFlat (BoundRaw 'percMin') $Nn $Per; $pxF=ToFlat (BoundRaw 'percMax') $Nn $Per
  $smF=ToFlat (BoundRaw 'supInvMin') $PN 1; $sxF=ToFlat (BoundRaw 'supInvMax') $PN 1
  $dmF=ToFlat (BoundRaw 'demInvMin') $Mm $Per; $dxF=ToFlat (BoundRaw 'demInvMax') $Mm $Per
  $shmF=ToFlat (BoundRaw 'shipMin') $PN $Mm; $shxF=ToFlat (BoundRaw 'shipMax') $PN $Mm
  $percMin=New-Object 'double[]' $PN; $percMax=New-Object 'double[]' $PN
  $supMin=New-Object 'double[]' $PN; $supMax=New-Object 'double[]' $PN
  for($p=0;$p -lt $Per;$p++){for($i=0;$i -lt $Nn;$i++){ $idx=$p*$Nn+$i; $percMin[$idx]=$pmF[$i*$Per+$p]; $percMax[$idx]=$pxF[$i*$Per+$p]; $supMin[$idx]=$smF[$p*$Nn+$i]; $supMax[$idx]=$sxF[$p*$Nn+$i] }}
  $demMin=New-Object 'double[]' $PM; $demMax=New-Object 'double[]' $PM
  for($p=0;$p -lt $Per;$p++){for($j=0;$j -lt $Mm;$j++){ $idx=$p*$Mm+$j; $demMin[$idx]=$dmF[$j*$Per+$p]; $demMax[$idx]=$dxF[$j*$Per+$p] }}
  $shipMin=New-Object 'double[]' ($PN*$Mm); $shipMax=New-Object 'double[]' ($PN*$Mm)
  for($row=0;$row -lt $PN;$row++){ for($j=0;$j -lt $Mm;$j++){ $shipMin[$row*$Mm+$j]=$shmF[$row*$Mm+$j]; $shipMax[$row*$Mm+$j]=$shxF[$row*$Mm+$j] }}
  $sum.Add("read bounds"); Flush

  # ---- zero probe ----
  $ws.Range($ship.a1).Value2=0.0; $ws.Range($perc.a1).Value2=0.0; $ws.Range($swd.a1).Value2=0.0; $ws.Range($sinj.a1).Value2=0.0; $ws.Range($dwd.a1).Value2=0.0; $ws.Range($dinj.a1).Value2=0.0
  $xl.CalculateFull()
  $sum.Add("zero calc done"); Flush
  $dbF=ToFlat (Vals $roleLhs['demBal'].a1) $Mm $Per
  $seF=ToFlat (Vals $roleLhs['supInvMax'].a1) $PN 1
  $deF=ToFlat (Vals $roleLhs['demInvMax'].a1) $Mm $Per
  $demand=New-Object 'double[]' $PM
  for($p=0;$p -lt $Per;$p++){for($j=0;$j -lt $Mm;$j++){ $demand[$p*$Mm+$j] = -1.0*$dbF[$j*$Per+$p] }}
  $initS=New-Object 'double[]' $Nn; for($i=0;$i -lt $Nn;$i++){ $initS[$i]=$seF[$i] }
  $initD=New-Object 'double[]' $Mm; for($j=0;$j -lt $Mm;$j++){ $initD[$j]=$deF[$j*$Per+0] }
  $sum.Add("read demand/init"); Flush

  # ---- totals ----
  $totDem=0.0; foreach($x in $demand){$totDem+=$x}
  $totIS=0.0; foreach($x in $initS){$totIS+=$x}
  $totID=0.0; foreach($x in $initD){$totID+=$x}
  $totPx=0.0; $totPm=0.0; for($k=0;$k -lt $PN;$k++){$totPx+=$contract[$k]*$percMax[$k];$totPm+=$contract[$k]*$percMin[$k]}
  $sum.Add("TOTAL demand=$(Fmt $totDem) initS=$(Fmt $totIS) initD=$(Fmt $totID) purchMax=$(Fmt $totPx) purchMin=$(Fmt $totPm)"); Flush

  # ---- write model (arrays already in emit order) ----
  function Emit($tag,$arr){ $lines.Add($tag + ' ' + (( $arr | ForEach-Object { Fmt $_ } ) -join ' ')) }
  $lines.Add("N $Nn"); $lines.Add("M $Mm"); $lines.Add("P $Per")
  Emit 'DEMAND' $demand
  Emit 'INITS' $initS
  Emit 'INITD' $initD
  Emit 'CONTRACT' $contract
  Emit 'PRICE' $price
  Emit 'PERCMIN' $percMin
  Emit 'PERCMAX' $percMax
  Emit 'SUPINVMIN' $supMin
  Emit 'SUPINVCAP' $supMax
  Emit 'DEMINVMIN' $demMin
  Emit 'DEMINVCAP' $demMax
  Emit 'TRANS' $trans
  Emit 'SHIPMIN' $shipMin
  Emit 'SHIPMAX' $shipMax
  [System.IO.File]::WriteAllLines($ModelOut, $lines)
  $sum.Add("DONE wrote model, lines=" + $lines.Count); Flush
  Write-Host "OK"
}
catch { $sum.Add("ERROR: " + ($_ | Out-String)); $sum.Add("STACK: " + $_.ScriptStackTrace); Flush; Write-Host "ERROR captured" }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
