param(
  [string]$wddPath = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\Web App Version\Test\AmeriGas monthly wdds vs normal 20 years.xlsx',
  [string]$Product = 'Weekly HT Heat Residential',
  [string]$outDir = 'C:\Users\johnsong\AppData\Local\KiroBuild\wdd'
)
$ErrorActionPreference='Stop'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$sumFile = Join-Path $outDir '_summary.txt'
$slines = New-Object System.Collections.Generic.List[string]
function S($s){ $slines.Add($s); [System.IO.File]::WriteAllLines($sumFile,$slines) }
$mName=@{'january'='Jan';'february'='Feb';'march'='Mar';'april'='Apr';'may'='May';'june'='Jun';'july'='Jul';'august'='Aug';'september'='Sep';'october'='Oct';'november'='Nov';'december'='Dec'}
$order=@('Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec','Jan','Feb','Mar')
$firstHalf=@('Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec')
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($wddPath,0,$true)
  function ReadSheet($name,$hasReg){
    $ws=$null; foreach($s in $wb.Worksheets){ if($s.Name -eq $name){ $ws=$s } }
    if(-not $ws){ return $null }
    $v=$ws.UsedRange.Value2; $rows=$v.GetUpperBound(0)
    $data=@{}   # region(or 0) -> year -> month -> pct
    for($r=2;$r -le $rows;$r++){
      if(([string]$v[$r,1]).Trim() -ne $Product){ continue }
      if($hasReg){ $reg=$v[$r,2]; try{$reg=[int]$reg}catch{continue}; $yr=$v[$r,3]; $mon=[string]$v[$r,4]; $pct=$v[$r,6] }
      else { $reg=0; $yr=$v[$r,3]; $mon=[string]$v[$r,4]; $pct=$v[$r,6] }
      if($null -eq $yr -or $null -eq $pct){ continue }
      $mk=$mName[([string]$mon).Trim().ToLower()]; if(-not $mk){ continue }
      try{$yi=[int]$yr}catch{continue}
      if(-not $data.ContainsKey($reg)){ $data[$reg]=@{} }
      if(-not $data[$reg].ContainsKey($yi)){ $data[$reg][$yi]=@{} }
      $data[$reg][$yi][$mk]=[double]$pct
    }
    return $data
  }
  $reg=ReadSheet 'regional_month_wdd_v_normal' $true
  $nat=ReadSheet 'national_month_wdd_v_normal' $false
  function WriteCsv($byYear,$path){
    $lines=New-Object System.Collections.Generic.List[string]
    $lines.Add('contract_year,'+($order -join ','))
    foreach($y in ($byYear.Keys | Sort-Object)){
      $first=$byYear[$y]; $second=$byYear[($y+1)]; if(-not $second){ continue }
      $vec=@(); $ok=$true
      foreach($m in $order){ $src= if($firstHalf -contains $m){$first}else{$second}; if(-not $src.ContainsKey($m)){$ok=$false;break}; $vec+=$src[$m] }
      if(-not $ok){ continue }
      $lines.Add(("{0}-{1:00}," -f $y,(($y+1)%100)) + (($vec|ForEach-Object{'{0:0.00000}' -f $_}) -join ','))
    }
    [System.IO.File]::WriteAllLines($path,$lines)
    return $lines.Count-1
  }
  if($nat -and $nat.ContainsKey(0)){ $n=WriteCsv $nat[0] (Join-Path $outDir 'wdd_national.csv'); S("national: $n years") }
  if($reg){ foreach($rg in ($reg.Keys | Sort-Object)){ $n=WriteCsv $reg[$rg] (Join-Path $outDir ("wdd_region$rg.csv")); S("region $rg : $n years") } }
  $wb.Close($false)
  S("DONE")
}
catch{ S("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
