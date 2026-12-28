param(
  [string[]]$srcs = @(
    'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\South\S LA 26-27 Working.xlsm',
    'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\Southeast\Carolinas 26-27 Working.xlsm'
  ),
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\solver_inspect.txt'
)
$ErrorActionPreference='Stop'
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
  return @{ fc=$c1; fr=$r1; cols=($c2-$c1+1); rows=($r2-$r1+1); a1=((ColL $c1)+$r1+':'+(ColL $c2)+$r2) }
}
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
function RefStr($wb,$mb,$n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
function ValOf($wb,$mb,$n){ $s=RefStr $wb $mb $n; $s=$s.TrimStart('='); return $s }
foreach($src in $srcs){
  $wb=$null
  try{
    L('=================================================================')
    L('FILE: ' + (Split-Path $src -Leaf))
    $wb=$xl.Workbooks.Open($src,0,$true)
    $mb=$wb.Worksheets.Item('ModelBase')
    $numRaw = ValOf $wb $mb 'solver_num'
    $num = 0; [void][int]::TryParse(($numRaw -replace '[^0-9\-]',''), [ref]$num)
    if($num -lt 1){ $num = 40 }
    L('  solver_num raw="'+$numRaw+'" -> scanning up to '+$num+' constraints')
    $demBal=$null; $supBal=$null
    for($k=1;$k -le $num;$k++){
      $lhs = RefStr $wb $mb ('solver_lhs'+$k)
      if(-not $lhs){ continue }
      $relRaw = ValOf $wb $mb ('solver_rel'+$k)
      $rel=0; [void][int]::TryParse(($relRaw -replace '[^0-9\-]',''), [ref]$rel)
      $p = ParseRef $lhs
      if(-not $p){ continue }
      if($rel -eq 2){
        if($p.cols -gt 1){ if(-not $demBal){ $demBal=$p; L('  [k='+$k+'] DEMBAL (rel==, multi-col): '+$p.a1+'  rows(M)='+$p.rows+' cols(P)='+$p.cols) } }
        else { if(-not $supBal){ $supBal=$p; L('  [k='+$k+'] SUPBAL (rel==, 1-col): '+$p.a1+'  rows='+$p.rows+' cols='+$p.cols) } }
      }
    }
    if($demBal){
      $fr=$demBal.fr; $fc=$demBal.fc
      foreach($cell in @(@(0,0),@(0,1),@(1,0))){
        $r=$fr+$cell[0]; $c=$fc+$cell[1]
        $f=[string]$mb.Cells($r,$c).Formula
        L('  DemBal('+($cell[0]+1)+','+($cell[1]+1)+') at '+(ColL $c)+$r+' formula = '+$f)
      }
      # parse demand input cell from balance(1,1)
      $f11=[string]$mb.Cells($fr,$fc).Formula
      $m=[regex]::Match($f11, '\)\s*-\s*\(\s*\$?([A-Z]+)\$?(\d+)')
      if($m.Success){
        $dcol=$m.Groups[1].Value; $drow=[int]$m.Groups[2].Value; $dci=ColNum $dcol
        L('  --> parsed DEMAND INPUT top-left = '+$dcol+$drow+'  (col idx '+$dci+')')
        L('  inferred demand input block = '+$dcol+$drow+':'+(ColL ($dci+$demBal.cols-1))+($drow+$demBal.rows-1)+'  (M='+$demBal.rows+' x P='+$demBal.cols+')')
        $lbls=@(); for($i=0;$i -lt [math]::Min($demBal.rows,4);$i++){ $lbls += ('['+[string]$mb.Cells($drow+$i,$dci-1).Value2+']') }
        L('  demand labels (col '+(ColL ($dci-1))+'): ' + ($lbls -join ' '))
        $firstVals=@(); for($i=0;$i -lt [math]::Min($demBal.cols,4);$i++){ $firstVals += [string]$mb.Cells($drow,$dci+$i).Value2 }
        L('  demand row1 first values (periods): ' + ($firstVals -join ' | '))
      } else { L('  !! balance(1,1) did not match demand-cell regex; need alternate parse') }
    } else { L('  !! no demand-balance constraint found') }
    $wb.Close($false)
  }
  catch{ L('  ERR: ' + ($_ | Out-String)); if($wb){ try{$wb.Close($false)}catch{} } }
}
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
