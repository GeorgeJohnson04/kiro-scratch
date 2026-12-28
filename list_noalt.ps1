$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\noalt_list.txt'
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
# canonical set (skip obvious duplicate variants to keep the list clean)
$files = Get-ChildItem $dir -Filter '*.xlsm' | Where-Object { $_.Name -notmatch 'HGedits|Working1|Working 2|v2 Working|Copy of|26-27 Midwest|GJ ' } | Sort-Object Name
L('RUNID ' + (Get-Date -Format 'HH:mm:ss') + '  "no other option" = a delivery point whose ONLY freight lane(s) are 1000-sentinels')
L('')
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$keepTot=0; $emptyTot=0; $keepLaneTot=0
foreach($f in $files){
  $wb=$null
  try{
    $wb=$xl.Workbooks.Open($f.FullName,0,$true)
    $mb=$wb.Worksheets.Item('ModelBase')
    function RefStr($n){ $s=''; try{$s=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $s){try{$s=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $s }
    function ValOf($n){ (RefStr $n).TrimStart('=') }
    $fb=ParseRef (RefStr 'Period1_p_Trans_Cost'); if(-not $fb){ L($f.Name+': no freight'); $wb.Close($false); continue }
    $N=$fb.rows; $M=$fb.cols
    $fv=$mb.Range($mb.Cells($fb.fr,$fb.fc),$mb.Cells($fb.fr+$N-1,$fb.fc+$M-1)).Value2
    # demand block via solver constraints (rel==2 multi-col)
    $num=0; [void][int]::TryParse(((ValOf 'solver_num') -replace '[^0-9\-]',''),[ref]$num); if($num -lt 1){$num=40}
    $db=$null
    for($k=1;$k -le $num;$k++){ $lhs=RefStr ('solver_lhs'+$k); if(-not $lhs){continue}; $rel=0; [void][int]::TryParse(((ValOf ('solver_rel'+$k)) -replace '[^0-9\-]',''),[ref]$rel); $pp=ParseRef $lhs; if($pp -and $rel -eq 2 -and $pp.cols -gt 1){ $db=$pp; break } }
    $dcol=0;$drow=0;$P=0;$dv=$null
    if($db){ $f11=[string]$mb.Cells($db.fr,$db.fc).Formula; $mm=[regex]::Match($f11,'\)\s*-\s*\(\s*\$?([A-Z]+)\$?(\d+)'); if($mm.Success){ $dcol=ColNum $mm.Groups[1].Value; $drow=[int]$mm.Groups[2].Value; $P=$db.cols; $dv=$mb.Range($mb.Cells($drow,$dcol),$mb.Cells($drow+$db.rows-1,$dcol+$P-1)).Value2 } }
    $hdr=$false; $modelKeep=0; $modelEmpty=0
    for($j=1;$j -le $M;$j++){
      $has1000=$false;$hasOther=$false;$cnt=0
      for($i=1;$i -le $N;$i++){ $x=$fv[$i,$j]; if($x -is [double]){ if([math]::Abs($x-1000) -lt 1e-6){$has1000=$true;$cnt++}else{$hasOther=$true} } }
      if($has1000 -and -not $hasOther){
        $lbl='(demand pt '+$j+')'; $dem=-1.0
        if($dv -and $drow -gt 0){ $lbl=[string]$mb.Cells($drow+$j-1,$dcol-1).Value2; $dem=0.0; for($p=1;$p -le $P;$p++){ $xx=$dv[$j,$p]; if($xx -is [double]){$dem+=$xx} } }
        if(-not $hdr){ L('=== '+$f.Name+' ==='); $hdr=$true }
        if($dem -gt 0.001){ L(('   KEEP  {0,-28} demand={1,8:n0}  ({2} 1000-lane(s))' -f $lbl,$dem,$cnt)); $keepTot++; $modelKeep++; $keepLaneTot+=$cnt }
        else { L(('   blank {0,-28} demand={1,8}  ({2} 1000-lane(s))  <-- empty placeholder, safe to blank' -f $lbl,'0',$cnt)); $emptyTot++; $modelEmpty++ }
      }
    }
    if($hdr){ L(('   -> keep '+$modelKeep+' lane-group(s) for real demand; '+$modelEmpty+' empty placeholder(s)')) }
    $wb.Close($false)
  }
  catch{ L($f.Name+' ERR '+$_.Exception.Message); if($wb){try{$wb.Close($false)}catch{}} }
}
L('')
L('================= SUMMARY =================')
L('Delivery points with NO OTHER OPTION that have REAL demand (keep their 1000-lane): ' + $keepTot + '  (total ' + $keepLaneTot + ' lanes)')
L('Empty placeholder points with only 1000-lanes (safe to blank): ' + $emptyTot)
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
