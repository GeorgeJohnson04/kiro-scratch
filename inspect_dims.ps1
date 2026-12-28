param(
  [string[]]$srcs = @(
    'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\South\S LA 26-27 Working.xlsm',
    'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\Southeast\Carolinas 26-27 Working.xlsm'
  ),
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\inspect_dims.txt'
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
  return @{ fc=$c1; fr=$r1; cols=($c2-$c1+1); rows=($r2-$r1+1) }
}
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
function RefStr($wb,$mb,$n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
function Describe($wb,$mb,$n){
  $ref=RefStr $wb $mb $n
  if(-not $ref){ return $null }
  $p=ParseRef $ref
  if(-not $p){ return @{ ref=$ref } }
  $p.ref=$ref; return $p
}
foreach($src in $srcs){
  $wb=$null
  try{
    L('=================================================================')
    L('FILE: ' + (Split-Path $src -Leaf))
    $wb=$xl.Workbooks.Open($src,0,$true)
    $tabs=@(); foreach($s in $wb.Worksheets){ $tc='none'; try{ if($s.Tab.Color){$tc=[string]$s.Tab.Color} }catch{}; $tabs+=($s.Name+':'+$tc) }
    L('  tabs: ' + ($tabs -join ' | '))
    $mb=$null; try{ $mb=$wb.Worksheets.Item('ModelBase') }catch{}
    if($null -eq $mb){ L('  !! no ModelBase sheet'); $wb.Close($false); continue }

    $P=0; for($n=1;$n -le 24;$n++){ if((RefStr $wb $mb ("Period"+$n+"_p_Trans_Cost"))){ $P=$n } else { break } }
    L('  P (periods) = ' + $P)

    foreach($nm in 'Period1_p_Trans_Cost','Period1_p_Contract','Period1_p_Price','Period1_p_Perc','DemBal'){
      $d=Describe $wb $mb $nm
      if($d -and $d.fc){ L('  '+$nm+': '+(ColL $d.fc)+$d.fr+'  firstRow='+$d.fr+' firstCol='+$d.fc+'('+(ColL $d.fc)+') rows='+$d.rows+' cols='+$d.cols+'  ['+$d.ref+']') }
      elseif($d){ L('  '+$nm+': (unparsed) '+$d.ref) }
      else { L('  !! no '+$nm) }
    }

    $db=Describe $wb $mb 'DemBal'
    if($db -and $db.fc){
      $f=[string]$mb.Cells($db.fr,$db.fc).Formula
      L('  DemBal(1,1) at '+(ColL $db.fc)+$db.fr+' formula = ' + $f)
      $m=[regex]::Match($f, '\)\s*-\s*\(\s*\$?([A-Z]+)\$?(\d+)')
      if($m.Success){
        $dcol=$m.Groups[1].Value; $drow=[int]$m.Groups[2].Value; $colIdx=ColNum $dcol
        L('  --> parsed DEMAND cell = '+$dcol+$drow+'  (data col idx '+$colIdx+', label col idx '+($colIdx-1)+')')
        $lbls=@(); for($i=0;$i -lt 3;$i++){ $lbls += [string]$mb.Cells($drow+$i,$colIdx-1).Value2 }
        L('  first demand labels: ' + ($lbls -join ' | '))
        $mh=@(); for($p=0;$p -lt [math]::Min($P,6);$p++){ $mh += [string]$mb.Cells($drow-1,$colIdx+$p).Value2 }
        L('  month header row ('+($drow-1)+') first vals: ' + ($mh -join ' | '))
      } else { L('  !! DemBal formula did not match demand-cell regex') }
    }

    # header label cells one row above each key block (col C)
    $hc=@()
    foreach($pair in @(@('supply','Period1_p_Contract'),@('price','Period1_p_Price'),@('perc','Period1_p_Perc'),@('trans','Period1_p_Trans_Cost'),@('demand','DemBal'))){
      $d=Describe $wb $mb $pair[1]
      if($d -and $d.fr){ $hr=$d.fr-1; $txt=[string]$mb.Cells($hr,3).Value2; $hc += ($pair[0]+'@C'+$hr+'="'+$txt+'"') }
    }
    L('  header label cells (colC, row above block): ' + ($hc -join '  '))

    $ur=$mb.UsedRange; $uv=$ur.Value2; $cnt=0
    if($uv){ $ro=$uv.GetUpperBound(0); $co=$uv.GetUpperBound(1); for($r=1;$r -le $ro;$r++){ for($c=1;$c -le $co;$c++){ $x=$uv[$r,$c]; if($x -is [double] -and [math]::Abs($x-1000) -lt 1e-6){ $cnt++ } } } }
    L('  cells ==1000 on ModelBase (period1 sentinels, approx): ' + $cnt)

    $wb.Close($false)
  }
  catch{ L('  ERR: ' + ($_ | Out-String)); if($wb){ try{$wb.Close($false)}catch{} } }
}
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
