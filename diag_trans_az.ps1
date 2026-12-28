param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\diag_trans_az.txt'
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($out,$o) }
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($az,0,$true)
  $mb=$wb.Worksheets.Item('ModelBase')
  function NameRT($n){ $r=''; try{$r=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $r){try{$r=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $r }
  function A1($s){ $a=$s.TrimStart('='); if($a -match '!'){ $a=$a.Split('!')[1] }; return $a }
  for($p=1;$p -le 12;$p++){
    $rt=NameRT ("Period" + $p + "_p_Trans_Cost")
    if(-not $rt){ L("Period$p`_p_Trans_Cost = <none>"); continue }
    $rng=$mb.Range((A1 $rt)); $v=$rng.Value2
    $n1000=0; $n0=0; $nblank=0; $nr=$rng.Rows.Count; $nc=$rng.Columns.Count
    for($r=1;$r -le $nr;$r++){ for($c=1;$c -le $nc;$c++){
      $x=$v[$r,$c]
      if($null -eq $x){ $nblank++ }
      elseif($x -is [double]){ if([math]::Abs($x-1000) -lt 0.0001){$n1000++} elseif([math]::Abs($x) -lt 1e-9){$n0++} }
    }}
    L(("Period{0}_p_Trans_Cost -> {1}  | ==1000:{2}  ==0:{3}  blank:{4}" -f $p,(A1 $rt),$n1000,$n0,$nblank))
  }
  # count ==1000 anywhere on ModelBase (display blocks too)
  $ur=$mb.UsedRange.Value2; $rows=$ur.GetUpperBound(0); $cols=$ur.GetUpperBound(1); $tot1000=0
  for($r=1;$r -le $rows;$r++){ for($c=1;$c -le $cols;$c++){ $x=$ur[$r,$c]; if($x -is [double] -and [math]::Abs($x-1000) -lt 0.0001){ $tot1000++ } }}
  L("TOTAL cells ==1000 anywhere on ModelBase now: $tot1000")
  # sample display-block cell that was 1000 (period 2 area r138 col D) formula?
  foreach($a in @('D120','D138','D156')){ $cc=$mb.Range($a); L("$a hasFormula=" + $cc.HasFormula + " formula=" + [string]$cc.Formula + " value=" + [string]$cc.Value2) }
  $wb.Close($false)
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
