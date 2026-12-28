param(
  [string]$src='c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\West\AZ 26-27 Working.xlsm',
  [string]$dstDir='C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot',
  [string]$out='C:\Users\johnsong\AppData\Local\KiroBuild\az_inspect.txt'
)
$ErrorActionPreference='Stop'
New-Item -ItemType Directory -Force -Path $dstDir | Out-Null
$dst = Join-Path $dstDir (Split-Path $src -Leaf)
Copy-Item -LiteralPath $src -Destination $dst -Force
$o = New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($out,$o) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($dst,0,$true)
  L("sheets: " + (($wb.Worksheets | ForEach-Object { $_.Name }) -join ', '))
  $ws=$wb.Worksheets.Item('ModelBase')
  function NameRT($n){ $r=''; try{$r=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $r){try{$r=[string]$ws.Names.Item($n).RefersTo}catch{}}; return $r }
  function A1($s){ $a=$s.TrimStart('='); if($a -match '!'){ $a=$a.Split('!')[1] }; return $a }
  $adj = NameRT 'solver_adj'
  L("solver_adj = $adj")
  $num=10; try{$num=[int]((NameRT 'solver_num').TrimStart('='))}catch{}
  for($k=1;$k -le $num;$k++){
    $lhs=NameRT "solver_lhs$k"; if(-not $lhs){continue}
    $rel=[int]((NameRT "solver_rel$k").TrimStart('='))
    $rng=$ws.Range((A1 $lhs))
    $f=''; try{ $f=[string]$rng.Cells(1,1).Formula }catch{}
    L(("c{0} rel={1} dims={2}x{3} lhs={4}" -f $k,$rel,$rng.Rows.Count,$rng.Columns.Count,$lhs))
    if($rel -eq 2){ L("     f[1,1]=$f") }
  }
  # period-1 contract/price names (supply labels nearby)
  foreach($nm in @('Period1_p_Contract','Period1_p_Demand','Period1_p_Trans_Cost','Period1_p_Perc')){
    $rt=NameRT $nm; if($rt){ L("$nm = $rt") }
  }
  # dump column C labels + columns A..E for rows 1..160 that are non-empty (to see layout: supply block, demand block, plant names)
  L("---- ModelBase non-empty labels rows 1..170 (col A,B,C | D | E) ----")
  for($r=1;$r -le 170;$r++){
    $cA=[string]$ws.Range("A$r").Text; $cB=[string]$ws.Range("B$r").Text; $cC=[string]$ws.Range("C$r").Text
    $cD=[string]$ws.Range("D$r").Text; $cE=[string]$ws.Range("E$r").Text
    if(($cA+$cB+$cC+$cD+$cE).Trim().Length -gt 0){
      L(("r{0}: A='{1}' B='{2}' C='{3}' D='{4}' E='{5}'" -f $r,$cA,$cB,$cC,$cD,$cE))
    }
  }
  $wb.Close($false)
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
