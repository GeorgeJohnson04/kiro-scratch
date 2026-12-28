$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\test_pathb3.txt'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($out,$o) }
function ColNum([string]$s){ $n=0; foreach($ch in $s.ToCharArray()){ $n=$n*26 + ([int][char]$ch - 64) }; return $n }
function ParseRef([string]$s){
  if(-not $s){ return $null }
  $a=$s; if($a.Contains('!')){ $a=$a.Substring($a.LastIndexOf('!')+1) }
  $a=($a -replace '\$','')
  $p=$a.Split(':'); $m1=[regex]::Match($p[0],'([A-Z]+)(\d+)'); if(-not $m1.Success){return $null}
  $c1=ColNum $m1.Groups[1].Value; $r1=[int]$m1.Groups[2].Value
  if($p.Count -gt 1){ $m2=[regex]::Match($p[1],'([A-Z]+)(\d+)'); $c2=ColNum $m2.Groups[1].Value; $r2=[int]$m2.Groups[2].Value } else {$c2=$c1;$r2=$r1}
  return @{fc=$c1;fr=$r1;cols=($c2-$c1+1);rows=($r2-$r1+1)}
}
$bas='c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas'
$dir='C:\Users\johnsong\AppData\Local\KiroBuild\btn'
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}

function Blank1000($wb,$mb){
  function RS($n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
  $P=0; for($n=1;$n -le 24;$n++){ if((RS ('Period'+$n+'_p_Trans_Cost'))){$P=$n}else{break} }
  $xl.Calculation=-4135; $tot=0
  for($pp=1;$pp -le $P;$pp++){
    $b=ParseRef (RS ('Period'+$pp+'_p_Trans_Cost')); if(-not $b){continue}
    $vals=$mb.Range($mb.Cells($b.fr,$b.fc),$mb.Cells($b.fr+$b.rows-1,$b.fc+$b.cols-1)).Value2
    for($r=1;$r -le $b.rows;$r++){ for($c=1;$c -le $b.cols;$c++){ $x=$vals[$r,$c]; if($x -is [double] -and [math]::Abs($x-1000) -lt 1e-6){ $mb.Cells($b.fr+$r-1,$b.fc+$c-1).ClearContents() | Out-Null; $tot++ } } }
  }
  $xl.Calculation=-4105; $xl.Calculate(); return $tot
}
function ImportNew($wb){ foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }; $wb.VBProject.VBComponents.Import($bas) | Out-Null }

# 1) Alaska with NEW macro: feasible then blanked (expect NO OPEN LANE)
$tmp="$dir\..\t3_alaska.xlsm"; Copy-Item "$dir\Alaska 26-27 Baseline.xlsm" $tmp -Force
$wb=$xl.Workbooks.Open($tmp,0,$false); $mb=$wb.Worksheets.Item('ModelBase'); ImportNew $wb
L('ALASKA new as-is : ' + [string]$xl.Run('KiroSolveSilent'))
$t=Blank1000 $wb $mb; L('ALASKA blanked '+$t+' : ' + [string]$xl.Run('KiroSolveSilent'))
$wb.Close($false); Remove-Item $tmp -Force -EA SilentlyContinue

# 2) WI-IA-MN with NEW macro as-is (expect LIMITED BY SUPPLY)
$tmp="$dir\..\t3_wi.xlsm"; Copy-Item "$dir\WI-IA-MN 26-27 Baseline.xlsm" $tmp -Force
$wb=$xl.Workbooks.Open($tmp,0,$false); ImportNew $wb
L('WI-IA-MN new as-is: ' + [string]$xl.Run('KiroSolveSilent'))
$wb.Close($false); Remove-Item $tmp -Force -EA SilentlyContinue

# 3) WI-IA-MN with OLD macro as-is (regression check: should be INFEASIBLE short 276)
$tmp="$dir\..\t3_wi_old.xlsm"; Copy-Item "$dir\WI-IA-MN 26-27 Baseline.xlsm" $tmp -Force
$wb=$xl.Workbooks.Open($tmp,0,$false)
L('WI-IA-MN OLD as-is: ' + [string]$xl.Run('KiroSolveSilent'))
$wb.Close($false); Remove-Item $tmp -Force -EA SilentlyContinue

try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
