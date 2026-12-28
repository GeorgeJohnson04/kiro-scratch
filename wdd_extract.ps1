param(
  [string]$wddPath = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\Web App Version\Test\AmeriGas monthly wdds vs normal 20 years.xlsx',
  [int]$Region = 53,
  [string]$Product = 'Weekly HT Heat Residential',
  [string]$Csv = 'C:\Users\johnsong\AppData\Local\KiroBuild\wdd_region53.csv',
  [string]$Sum = 'C:\Users\johnsong\AppData\Local\KiroBuild\wdd_summary.txt'
)
$ErrorActionPreference='Stop'
$mName = @{ 'january'='Jan';'february'='Feb';'march'='Mar';'april'='Apr';'may'='May';'june'='Jun';'july'='Jul';'august'='Aug';'september'='Sep';'october'='Oct';'november'='Nov';'december'='Dec' }
$order = @('Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec','Jan','Feb','Mar')
$firstHalf = @('Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec')
$slines = New-Object System.Collections.Generic.List[string]
function S($s){ $slines.Add($s); [System.IO.File]::WriteAllLines($Sum,$slines) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($wddPath,0,$true)
  S("sheets: " + (($wb.Worksheets | ForEach-Object { $_.Name }) -join ', '))
  function ReadSheet($name,$hasRegion){
    $ws=$null; foreach($s in $wb.Worksheets){ if($s.Name -eq $name){ $ws=$s } }
    if(-not $ws){ return $null }
    $v = $ws.UsedRange.Value2    # 2D array [1..rows,1..cols]
    $rows = $v.GetUpperBound(0); $cols=$v.GetUpperBound(1)
    $data = @{}   # year -> @{month->pct}
    for($r=2;$r -le $rows;$r++){
      $prod = [string]$v[$r,1]
      if($prod.Trim() -ne $Product){ continue }
      if($hasRegion){
        $reg = $v[$r,2]; if($null -eq $reg){ continue }
        try { if([int]$reg -ne $Region){ continue } } catch { continue }
        $yr=$v[$r,3]; $mon=[string]$v[$r,4]; $pct=$v[$r,6]
      } else {
        $yr=$v[$r,3]; $mon=[string]$v[$r,4]; $pct=$v[$r,6]
      }
      if($null -eq $yr -or $null -eq $pct){ continue }
      $mk = $mName[$mon.Trim().ToLower()]; if(-not $mk){ continue }
      try { $yi=[int]$yr } catch { continue }
      if(-not $data.ContainsKey($yi)){ $data[$yi]=@{} }
      $data[$yi][$mk]=[double]$pct
    }
    return $data
  }
  $reg = ReadSheet 'regional_month_wdd_v_normal' $true
  $nat = ReadSheet 'national_month_wdd_v_normal' $false
  $regYears = if($reg){ ($reg.Keys | Measure-Object).Count } else { 0 }
  S("region $Region years found (regional sheet): $regYears")
  $src = if($regYears -gt 0){ $reg } else { S("falling back to NATIONAL series"); $nat }
  if(-not $src){ S('NO DATA'); throw 'no wdd data' }
  # build contract-year vectors Apr(Y)..Dec(Y), Jan(Y+1)..Mar(Y+1)
  $lines = New-Object System.Collections.Generic.List[string]
  $lines.Add('contract_year,' + ($order -join ','))
  $allPct = New-Object System.Collections.Generic.List[double]
  $years = $src.Keys | Sort-Object
  foreach($y in $years){
    $first=$src[$y]; $second=$src[($y+1)]
    if(-not $second){ continue }
    $vec=@(); $ok=$true
    foreach($m in $order){
      $srcMap = if($firstHalf -contains $m){ $first } else { $second }
      if(-not $srcMap.ContainsKey($m)){ $ok=$false; break }
      $vec += $srcMap[$m]
    }
    if(-not $ok){ continue }
    foreach($p in $vec){ $allPct.Add($p) }
    $label = "$y-" + (($y+1) % 100).ToString('00')
    $lines.Add($label + ',' + (($vec | ForEach-Object { '{0:0.00000}' -f $_ }) -join ','))
  }
  [System.IO.File]::WriteAllLines($Csv,$lines)
  S("contract-year rows written: " + ($lines.Count-1))
  if($allPct.Count){ S(("pct scale: min={0:0.0000} max={1:0.0000}" -f ($allPct | Measure-Object -Minimum).Minimum, ($allPct | Measure-Object -Maximum).Maximum)) }
  if($lines.Count -gt 1){ S("sample row: " + $lines[1]) }
  if($lines.Count -gt 2){ S("sample row: " + $lines[$lines.Count-1]) }
  $wb.Close($false)
}
catch{ S("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
