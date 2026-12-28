$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\test_lanes.txt'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($out,$o) }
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
$dir='C:\Users\johnsong\AppData\Local\KiroBuild\btn'
$files=@('Alaska 26-27 Baseline.xlsm','Carolinas 26-27 Baseline.xlsm','S TX 26-27 Baseline.xlsm','West Rail Terminal 26-27 Baseline.xlsm')
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
foreach($fn in $files){
  $p=Join-Path $dir $fn
  $wb=$null
  try{
    # work on a throwaway copy so we never save blanked lanes
    $tmp=Join-Path 'C:\Users\johnsong\AppData\Local\KiroBuild' ('lane_'+$fn)
    Copy-Item $p $tmp -Force
    L('================= ' + $fn + ' =================')
    $wb=$xl.Workbooks.Open($tmp,0,$false)
    $mb=$wb.Worksheets.Item('ModelBase')
    function RefStr($n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
    $P=0; for($n=1;$n -le 24;$n++){ if((RefStr ('Period'+$n+'_p_Trans_Cost'))){ $P=$n } else { break } }

    $s1=[string]$xl.Run('KiroSolveSilent')
    L('  SOLVE as-is (1000-lanes present): ' + $s1)

    # blank all ==1000 freight cells across all periods
    $xl.Calculation=-4135
    $tot=0
    for($pp=1;$pp -le $P;$pp++){
      $b=ParseRef (RefStr ('Period'+$pp+'_p_Trans_Cost')); if(-not $b){ continue }
      for($r=0;$r -lt $b.rows;$r++){
        for($c=0;$c -lt $b.cols;$c++){
          $cell=$mb.Cells($b.fr+$r,$b.fc+$c)
          $v=$cell.Value2
          if($v -is [double] -and [math]::Abs($v-1000) -lt 1e-6){ $cell.ClearContents(); $tot++ }
        }
      }
    }
    $xl.Calculation=-4105; $xl.Calculate()
    L('  blanked 1000-lanes (all periods): ' + $tot)

    $s2=[string]$xl.Run('KiroSolveSilent')
    L('  SOLVE after blanking: ' + $s2)

    $f1 = ($s1 -match 'OPTIMAL'); $f2 = ($s2 -match 'OPTIMAL')
    L('  >>> feasible before=' + $f1 + '  feasible after=' + $f2 + '  ' + $(if($f1 -and -not $f2){'*** BLANKING BROKE FEASIBILITY ***'}else{''}))

    $wb.Close($false)
    Remove-Item $tmp -Force -ErrorAction SilentlyContinue
  }
  catch{ L('  ERR: '+($_|Out-String)); if($wb){try{$wb.Close($false)}catch{}} }
}
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
