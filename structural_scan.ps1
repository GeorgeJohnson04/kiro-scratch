$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\structural_scan.txt'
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
$files = Get-ChildItem $dir -Filter '*.xlsm' | Sort-Object Name
L('RUNID ' + (Get-Date -Format 'HH:mm:ss') + '  (read-only structural reachability scan)')
L('Legend: demand point is "1000-only" if its ONLY usable freight lanes are 1000-sentinels (blanking them makes it unreachable).')
L('')
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$breakers=New-Object System.Collections.Generic.List[string]
foreach($f in $files){
  $wb=$null
  try{
    $wb=$xl.Workbooks.Open($f.FullName,0,$true)   # READ ONLY
    $mb=$wb.Worksheets.Item('ModelBase')
    $ref=''; try{$ref=[string]$wb.Names.Item('Period1_p_Trans_Cost').RefersTo}catch{}; if(-not $ref){try{$ref=[string]$mb.Names.Item('Period1_p_Trans_Cost').RefersTo}catch{}}
    $b=ParseRef $ref
    if(-not $b){ L(('{0,-45} (no Trans_Cost name)' -f $f.Name)); $wb.Close($false); continue }
    $vals=$mb.Range($mb.Cells($b.fr,$b.fc),$mb.Cells($b.fr+$b.rows-1,$b.fc+$b.cols-1)).Value2
    $N=$b.rows; $M=$b.cols   # rows=supply, cols=demand
    $k1000=0; $kreal=0; $onlyCols=0
    for($j=1;$j -le $M;$j++){
      $hasReal=$false; $has1000=$false
      for($i=1;$i -le $N;$i++){
        $x=$vals[$i,$j]
        if($x -is [double]){
          if([math]::Abs($x-1000) -lt 1e-6){ $has1000=$true; $k1000++ }
          else { $hasReal=$true; $kreal++ }   # real cost or 0 (delivered) = a kept, usable lane
        }
      }
      if($has1000 -and -not $hasReal){ $onlyCols++ }
    }
    $flag = if($onlyCols -gt 0){'  <== BREAKS: '+$onlyCols+' demand pt(s) become unreachable'}else{'  ok'}
    L(('{0,-45} supply={1,3} demand={2,3}  1000-lanes={3,5}  real/0-lanes={4,5}  1000-only-demand={5,3}{6}' -f $f.Name,$N,$M,$k1000,$kreal,$onlyCols,$flag))
    if($onlyCols -gt 0){ $breakers.Add($f.Name + ' ('+$onlyCols+')') }
    $wb.Close($false)
  }
  catch{ L(('{0,-45} ERR {1}' -f $f.Name,$_.Exception.Message)); if($wb){try{$wb.Close($false)}catch{}} }
}
L('')
L('SUMMARY: models where blanking all 1000-lanes makes some demand unreachable:')
if($breakers.Count -eq 0){ L('  (none)') } else { foreach($b in $breakers){ L('  '+$b) } }
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
