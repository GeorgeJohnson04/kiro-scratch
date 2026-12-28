$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\test_pathb.txt'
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
$src='C:\Users\johnsong\AppData\Local\KiroBuild\btn\Alaska 26-27 Baseline.xlsm'
$tmp='C:\Users\johnsong\AppData\Local\KiroBuild\pathb_alaska.xlsm'
Copy-Item $src $tmp -Force
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($tmp,0,$false)
  $mb=$wb.Worksheets.Item('ModelBase')
  function RefStr($n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
  # import the UPDATED macro
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null
  L('updated KiroSolver imported')

  # TEST A: feasible as-is -> must be unchanged (penny match 3,275,136.24)
  $a=[string]$xl.Run('KiroSolveSilent')
  L('TEST A (feasible, 1000-lanes present): ' + $a)
  L('   penny-match 3,275,136.24 : ' + ($a -match '3,275,136\.24'))

  # TEST B: blank ALL 1000-lanes, then solve -> expect PARTIAL OPTIMAL + unmet
  $P=0; for($n=1;$n -le 24;$n++){ if((RefStr ('Period'+$n+'_p_Trans_Cost'))){$P=$n}else{break} }
  $xl.Calculation=-4135
  $tot=0
  for($pp=1;$pp -le $P;$pp++){
    $b=ParseRef (RefStr ('Period'+$pp+'_p_Trans_Cost')); if(-not $b){continue}
    $vals=$mb.Range($mb.Cells($b.fr,$b.fc),$mb.Cells($b.fr+$b.rows-1,$b.fc+$b.cols-1)).Value2
    for($r=1;$r -le $b.rows;$r++){
      for($c=1;$c -le $b.cols;$c++){
        $x=$vals[$r,$c]
        if($x -is [double] -and [math]::Abs($x-1000) -lt 1e-6){
          $mb.Cells($b.fr+$r-1,$b.fc+$c-1).ClearContents() | Out-Null
          $tot++
        }
      }
    }
  }
  $xl.Calculation=-4105; $xl.Calculate()
  L('blanked 1000-lanes: ' + $tot)
  $bb=[string]$xl.Run('KiroSolveSilent')
  L('TEST B (all 1000-lanes blank): ' + $bb)
  L('   is partial  : ' + ($bb -match 'partial'))
  L('   reports unmet: ' + ($bb -match 'UNMET'))

  $wb.Close($false)
  Remove-Item $tmp -Force -ErrorAction SilentlyContinue
}
catch{ L('ERR: '+($_|Out-String)); if($wb){try{$wb.Close($false)}catch{}} }
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
