$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\refined_scan.txt'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($out,$o) }
function ColNum([string]$s){ $n=0; foreach($ch in $s.ToCharArray()){ $n=$n*26 + ([int][char]$ch - 64) }; return $n }
function ColL([int]$n){ $s=''; while($n -gt 0){ $m=($n-1)%26; $s=[char](65+$m)+$s; $n=[int][math]::Floor(($n-1)/26) }; return $s }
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
# only the canonical set (one per area) to keep it focused
$files = Get-ChildItem $dir -Filter '*.xlsm' | Where-Object { $_.Name -notmatch 'HGedits|Working1|Working 2|v2 Working|Copy of|Midwest\.xlsm|GJ ' } | Sort-Object Name
L('RUNID ' + (Get-Date -Format 'HH:mm:ss') + '  (TRUE breakage: 1000-only demand points that have POSITIVE demand)')
L('')
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$realBreakers=New-Object System.Collections.Generic.List[string]
foreach($f in $files){
  $wb=$null
  try{
    $wb=$xl.Workbooks.Open($f.FullName,0,$true)
    $mb=$wb.Worksheets.Item('ModelBase')
    function RefStr($n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
    function ValOf($n){ $s=RefStr $n; return ($s.TrimStart('=')) }
    # freight block
    $fb=ParseRef (RefStr 'Period1_p_Trans_Cost'); if(-not $fb){ L(('{0,-34} no freight' -f $f.Name)); $wb.Close($false); continue }
    $N=$fb.rows; $M=$fb.cols
    $fv=$mb.Range($mb.Cells($fb.fr,$fb.fc),$mb.Cells($fb.fr+$N-1,$fb.fc+$M-1)).Value2
    # demand-balance block from solver constraints (rel==2, multi-col)
    $num=0; [void][int]::TryParse(((ValOf 'solver_num') -replace '[^0-9\-]',''),[ref]$num); if($num -lt 1){$num=40}
    $db=$null
    for($k=1;$k -le $num;$k++){
      $lhs=RefStr ('solver_lhs'+$k); if(-not $lhs){continue}
      $rel=0; [void][int]::TryParse(((ValOf ('solver_rel'+$k)) -replace '[^0-9\-]',''),[ref]$rel)
      $pp=ParseRef $lhs; if(-not $pp){continue}
      if($rel -eq 2 -and $pp.cols -gt 1){ $db=$pp; break }
    }
    if(-not $db){ L(('{0,-34} no demand-balance' -f $f.Name)); $wb.Close($false); continue }
    $f11=[string]$mb.Cells($db.fr,$db.fc).Formula
    $mm=[regex]::Match($f11,'\)\s*-\s*\(\s*\$?([A-Z]+)\$?(\d+)')
    if(-not $mm.Success){ L(('{0,-34} demand parse fail' -f $f.Name)); $wb.Close($false); continue }
    $dcol=ColNum $mm.Groups[1].Value; $drow=[int]$mm.Groups[2].Value
    $P=$db.cols; $Md=$db.rows
    $dv=$mb.Range($mb.Cells($drow,$dcol),$mb.Cells($drow+$Md-1,$dcol+$P-1)).Value2
    # per demand point j: total demand + freight classification
    $lim=[math]::Min($M,$Md)
    $emptyOnly=0; $realBreak=0; $details=@()
    for($j=1;$j -le $lim;$j++){
      $dem=0.0; for($p=1;$p -le $P;$p++){ $x=$dv[$j,$p]; if($x -is [double]){ $dem+=$x } }
      $hasReal=$false; $has1000=$false
      for($i=1;$i -le $N;$i++){ $x=$fv[$i,$j]; if($x -is [double]){ if([math]::Abs($x-1000) -lt 1e-6){$has1000=$true}else{$hasReal=$true} } }
      if($has1000 -and -not $hasReal){
        if($dem -gt 0.001){ $realBreak++; $lbl=[string]$mb.Cells($drow+$j-1,$dcol-1).Value2; $details+=($lbl+' d='+[math]::Round($dem,0)) }
        else { $emptyOnly++ }
      }
    }
    $flag = if($realBreak -gt 0){'  <== '+$realBreak+' REAL stranded: '+($details -join '; ')}else{'  ok (only empty placeholders affected)'}
    L(('{0,-34} demand={1,3} 1000-only: empty={2} REAL={3}{4}' -f $f.Name,$Md,$emptyOnly,$realBreak,$flag))
    if($realBreak -gt 0){ $realBreakers.Add($f.Name+' : '+($details -join '; ')) }
    $wb.Close($false)
  }
  catch{ L(('{0,-34} ERR {1}' -f $f.Name,$_.Exception.Message)); if($wb){try{$wb.Close($false)}catch{}} }
}
L('')
L('==== MODELS WITH REAL STRANDED DEMAND (positive demand reachable only via a 1000-lane) ====')
if($realBreakers.Count -eq 0){ L('  (none - all 1000-only points are empty placeholders; blanking is SAFE)') } else { foreach($b in $realBreakers){ L('  '+$b) } }
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
