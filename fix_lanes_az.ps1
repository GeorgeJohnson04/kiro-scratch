param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\fix_lanes_az.txt'
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($out,$o) }
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($az,0,$false)
  $mb=$wb.Worksheets.Item('ModelBase')
  function NameRT($n){ $r=''; try{$r=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $r){try{$r=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $r }
  function A1($s){ $a=$s.TrimStart('='); if($a -match '!'){ $a=$a.Split('!')[1] }; return $a }
  $xl.Calculation=-4135  # MANUAL so formula copies do not cascade while editing

  # do-not-choose positions = currently-blank cells in period 1 (the 136 I blanked earlier)
  $p1=$mb.Range((A1 (NameRT 'Period1_p_Trans_Cost')))
  $v1=$p1.Value2; $nr=$p1.Rows.Count; $nc=$p1.Columns.Count
  $pos=New-Object System.Collections.Generic.List[object]
  for($r=1;$r -le $nr;$r++){ for($c=1;$c -le $nc;$c++){ if($null -eq $v1[$r,$c]){ $pos.Add(@($r,$c)) } }}
  L("do-not-choose positions (blank in period 1): " + $pos.Count)

  # blank those same positions in periods 2..12 (currently =period1 => showing 0)
  $fixed=0
  for($p=2;$p -le 12;$p++){
    $rng=$mb.Range((A1 (NameRT ("Period" + $p + "_p_Trans_Cost"))))
    foreach($rc in $pos){ $rng.Cells($rc[0],$rc[1]).ClearContents(); $fixed++ }
  }
  L("blanked in periods 2-12: $fixed  (expect " + ($pos.Count*11) + ")")

  $xl.Calculation=-4105; $xl.Calculate()  # back to auto

  # verify: each period, how many do-not-choose positions are now blank vs numeric
  for($p=1;$p -le 12;$p++){
    $rng=$mb.Range((A1 (NameRT ("Period" + $p + "_p_Trans_Cost")))); $vv=$rng.Value2
    $bl=0; $num=0
    foreach($rc in $pos){ $x=$vv[$rc[0],$rc[1]]; if($null -eq $x){$bl++} else {$num++} }
    if($p -le 2 -or $p -eq 12){ L("period $p : do-not-choose blank=$bl numeric(not closed)=$num") }
  }
  # any ==1000 left anywhere?
  $ur=$mb.UsedRange; $uv=$ur.Value2; $ro=$uv.GetUpperBound(0); $co=$uv.GetUpperBound(1); $rem=@()
  for($r=1;$r -le $ro;$r++){ for($c=1;$c -le $co;$c++){ $x=$uv[$r,$c]; if($x -is [double] -and [math]::Abs($x-1000) -lt 0.0001){ $rem += ($ur.Cells($r,$c).Address($false,$false)) } }}
  L("cells still ==1000 on ModelBase: " + $rem.Count + "  " + ($rem -join ','))

  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null
  L("SOLVE (all do-not-choose lanes blank, all periods): " + [string]$xl.Run('KiroSolveSilent'))

  $wb.Save(); $wb.Close($false)
  L("SAVED")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
