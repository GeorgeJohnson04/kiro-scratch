$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\breakage_scan.txt'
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
$dir='C:\Users\johnsong\AppData\Local\KiroBuild\btn'
$models=@(
 'Alaska 26-27 Baseline.xlsm','Carolinas 26-27 Baseline.xlsm','IL-IN 26-27 Baseline.xlsm',
 'MI 26-27 Baseline.xlsm','S TX 26-27 Baseline.xlsm','TX-OK 26-27 Baseline.xlsm',
 'FL Spur 26-27 Baseline.xlsm','West Rail Terminal 26-27 Baseline.xlsm',
 'Northeast 26-27 Working.xlsm','NM-W TX 26-27 Working.xlsm'
)
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
function NewXl(){ $x=New-Object -ComObject Excel.Application; $x.Visible=$false;$x.DisplayAlerts=$false;$x.AskToUpdateLinks=$false;$x.EnableEvents=$false; try{$x.AutomationSecurity=1}catch{}; return $x }
$xl=NewXl
foreach($fn in $models){
  $src=Join-Path $dir $fn; $tmp=Join-Path 'C:\Users\johnsong\AppData\Local\KiroBuild' ('brk_'+$fn)
  $wb=$null
  try{
    Copy-Item $src $tmp -Force
    L('================= ' + $fn + ' =================')
    $wb=$xl.Workbooks.Open($tmp,0,$false)
    $mb=$wb.Worksheets.Item('ModelBase')
    function RefStr($n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
    $s1=[string]$xl.Run('KiroSolveSilent')
    $feas1 = ($s1 -match 'OPTIMAL')
    L('  as-is: ' + $s1)
    if(-not $feas1){ L('  >>> already infeasible as-is (blanking is moot); SKIP'); $wb.Close($false); Remove-Item $tmp -Force -EA SilentlyContinue; continue }
    $P=0; for($n=1;$n -le 24;$n++){ if((RefStr ('Period'+$n+'_p_Trans_Cost'))){$P=$n}else{break} }
    $xl.Calculation=-4135
    $tot=0
    for($pp=1;$pp -le $P;$pp++){
      $b=ParseRef (RefStr ('Period'+$pp+'_p_Trans_Cost')); if(-not $b){continue}
      $vals=$mb.Range($mb.Cells($b.fr,$b.fc),$mb.Cells($b.fr+$b.rows-1,$b.fc+$b.cols-1)).Value2
      for($r=1;$r -le $b.rows;$r++){
        $c=1
        while($c -le $b.cols){
          $x=$vals[$r,$c]
          if($x -is [double] -and [math]::Abs($x-1000) -lt 1e-6){
            $c2=$c
            while($c2 -lt $b.cols){ $xn=$vals[$r,$c2+1]; if($xn -is [double] -and [math]::Abs($xn-1000) -lt 1e-6){$c2++}else{break} }
            $mb.Range($mb.Cells($b.fr+$r-1,$b.fc+$c-1),$mb.Cells($b.fr+$r-1,$b.fc+$c2-1)).ClearContents() | Out-Null
            $tot += ($c2-$c+1); $c=$c2+1
          } else { $c++ }
        }
      }
    }
    $xl.Calculation=-4105; $xl.Calculate()
    $s2=[string]$xl.Run('KiroSolveSilent')
    $feas2 = ($s2 -match 'OPTIMAL')
    L('  blanked '+$tot+' lanes; after: ' + $s2)
    L('  >>> ' + $(if($feas1 -and -not $feas2){'BREAKS (feasible -> infeasible)'}elseif($feas1 -and $feas2){'OK (stays feasible)'}else{'n/a'}))
    $wb.Close($false); Remove-Item $tmp -Force -EA SilentlyContinue
  }
  catch{
    L('  ERR: '+$_.Exception.Message)
    if($wb){try{$wb.Close($false)}catch{}}
    try{$xl.Quit()}catch{}; try{[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null}catch{}
    Start-Sleep -Milliseconds 500; $xl=NewXl
  }
}
try{$xl.Quit()}catch{}; try{[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null}catch{}
L('DONE')
