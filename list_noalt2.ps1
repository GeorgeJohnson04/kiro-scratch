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
$files = Get-ChildItem $dir -Filter '*.xlsm' | Where-Object { $_.Name -notmatch 'HGedits|Working1|Working 2|v2 Working|Copy of|26-27 Midwest|GJ ' } | Sort-Object Name
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
L('"no other option" delivery point = ALL its freight lanes are 1000-sentinels (no real-cost or 0/delivered lane).')
L('Label read from the freight matrix header row. Real district labels look like "1730-City ST"; blank/generic = placeholder.')
L('')
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$realTot=0; $phTot=0
foreach($f in $files){
  $wb=$null
  try{
    L('.scanning ' + $f.Name)
    $wb=$xl.Workbooks.Open($f.FullName,0,$true)
    $mb=$wb.Worksheets.Item('ModelBase')
    $ref=''; try{$ref=[string]$wb.Names.Item('Period1_p_Trans_Cost').RefersTo}catch{}; if(-not $ref){try{$ref=[string]$mb.Names.Item('Period1_p_Trans_Cost').RefersTo}catch{}}
    $fb=ParseRef $ref; if(-not $fb){ L('   (no freight)'); $wb.Close($false); continue }
    $N=$fb.rows; $M=$fb.cols
    $fv=$mb.Range($mb.Cells($fb.fr,$fb.fc),$mb.Cells($fb.fr+$N-1,$fb.fc+$M-1)).Value2
    # demand-label header rows above the matrix
    $h1=$mb.Range($mb.Cells($fb.fr-1,$fb.fc),$mb.Cells($fb.fr-1,$fb.fc+$M-1)).Value2
    $h2=$mb.Range($mb.Cells($fb.fr-2,$fb.fc),$mb.Cells($fb.fr-2,$fb.fc+$M-1)).Value2
    $hdr=$false; $mReal=0; $mPh=0
    for($j=1;$j -le $M;$j++){
      $has1000=$false;$hasOther=$false;$cnt=0
      for($i=1;$i -le $N;$i++){ $x=$fv[$i,$j]; if($x -is [double]){ if([math]::Abs($x-1000) -lt 1e-6){$has1000=$true;$cnt++}else{$hasOther=$true} } }
      if($has1000 -and -not $hasOther){
        $lbl=[string]$h1[1,$j]; if($lbl.Trim() -eq ''){ $lbl=[string]$h2[1,$j] }
        $lbl=$lbl.Trim()
        $isReal = ($lbl -match '\d{3,4}')
        if(-not $hdr){ L('=== '+$f.Name+' ==='); $hdr=$true }
        if($isReal){ L(('   REAL?  col {0,-3} "{1}"  ({2} 1000-lane(s))' -f $j,$lbl,$cnt)); $realTot++; $mReal++ }
        else { L(('   placeholder col {0,-3} "{1}"  ({2} 1000-lane(s))' -f $j,$lbl,$cnt)); $phTot++; $mPh++ }
      }
    }
    if($hdr){ L('   -> '+$mReal+' look like REAL districts, '+$mPh+' look like placeholders') }
    $wb.Close($false)
  }
  catch{ L('   ERR '+$_.Exception.Message); if($wb){try{$wb.Close($false)}catch{}} }
}
L('')
L('================= SUMMARY =================')
L('"No other option" columns that look like REAL districts: ' + $realTot)
L('"No other option" columns that look like placeholders  : ' + $phTot)
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
