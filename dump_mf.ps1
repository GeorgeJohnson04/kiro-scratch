param(
  [string]$Path = 'C:\Users\johnsong\AppData\Local\KiroBuild\mf\MixedFormulator7.8.xlsm',
  [string]$OutDir = 'C:\Users\johnsong\AppData\Local\KiroBuild\mf'
)
$ErrorActionPreference='Stop'
$vbaDir = Join-Path $OutDir 'vba'
New-Item -ItemType Directory -Force -Path $vbaDir | Out-Null
$struct = New-Object System.Collections.Generic.List[string]
function Flush(){ [System.IO.File]::WriteAllLines((Join-Path $OutDir 'structure.txt'), $struct) }
$struct.Add("STARTED " + (Get-Date).ToString('s')); Flush

$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 3 } catch {}
$wb=$null
try {
  $wb = $xl.Workbooks.Open($Path, 0, $true)   # read-only
  $struct.Add("opened; sheets=" + $wb.Worksheets.Count); Flush

  # ---- VBA components ----
  $compInfo = New-Object System.Collections.Generic.List[string]
  try {
    $proj = $wb.VBProject
    foreach($comp in $proj.VBComponents){
      $nm = $comp.Name
      $tp = $comp.Type   # 1 std, 2 class, 3 msform, 100 document
      $cm = $comp.CodeModule
      $n = $cm.CountOfLines
      $code = ""
      if($n -gt 0){ $code = $cm.Lines(1,$n) }
      $safe = ($nm -replace '[^A-Za-z0-9_]','_')
      [System.IO.File]::WriteAllText((Join-Path $vbaDir ("{0}_{1}.txt" -f $tp,$safe)), $code)
      $compInfo.Add(("comp {0} type={1} lines={2}" -f $nm,$tp,$n))
    }
    $struct.Add("VBA components:"); foreach($l in $compInfo){ $struct.Add("  " + $l) }
  } catch {
    $struct.Add("VBPROJECT ERROR: " + $_.Exception.Message)
  }
  Flush

  # ---- sheets ----
  $struct.Add("")
  foreach($ws in $wb.Worksheets){
    $ur = $ws.UsedRange
    $struct.Add(("SHEET '{0}' used={1}x{2} @ r{3}c{4}" -f $ws.Name, $ur.Rows.Count, $ur.Columns.Count, $ur.Row, $ur.Column))
  }
  Flush

  # ---- defined names (first 80) ----
  $struct.Add(""); $struct.Add("DEFINED NAMES (workbook):")
  $cnt=0
  foreach($nm in $wb.Names){
    try { $struct.Add(("  {0} = {1}" -f $nm.Name, $nm.RefersTo)) } catch { $struct.Add("  <err name>") }
    $cnt++; if($cnt -ge 120){ $struct.Add("  ... (truncated)"); break }
  }
  Flush

  # ---- dump top-left block of each sheet (first 40 rows x 12 cols) as text ----
  foreach($ws in $wb.Worksheets){
    $struct.Add(""); $struct.Add(("=== SHEET '{0}' top 40x15 ===" -f $ws.Name))
    $rng = $ws.Range($ws.Cells(1,1), $ws.Cells(40,15))
    $v = $rng.Value2
    for($r=1;$r -le 40;$r++){
      $cells=@()
      for($c=1;$c -le 15;$c++){
        $x=$null
        if($v -is [System.Array]){ try { $x=$v.GetValue($r,$c) } catch {} }
        if($null -ne $x){ $s=[string]$x; if($s.Length -gt 18){ $s=$s.Substring(0,18) }; $cells += ("c$c=" + $s) }
      }
      if($cells.Count -gt 0){ $struct.Add(("r{0}: {1}" -f $r, ($cells -join ' | '))) }
    }
  }
  Flush
  $struct.Add("DONE"); Flush
  Write-Host "OK"
}
catch { $struct.Add("ERROR: " + ($_ | Out-String)); Flush; Write-Host "ERR" }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
