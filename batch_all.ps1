param(
  [string]$Filter = '.*',
  [string]$SrcRoot = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models',
  [string]$LocalOut = 'C:\Users\johnsong\AppData\Local\KiroBuild\out',
  [string]$Bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\_kiro_scratch\KiroSolver.bas',
  [string]$Summary = 'C:\Users\johnsong\AppData\Local\KiroBuild\batch_summary.txt'
)
$ErrorActionPreference='Stop'
$inv=[System.Globalization.CultureInfo]::InvariantCulture
$log = New-Object System.Collections.Generic.List[string]
function Flush(){ [System.IO.File]::WriteAllLines($Summary, $log) }
$log.Add("BATCH START " + (Get-Date).ToString('s')); Flush

$files = @(Get-ChildItem -Path $SrcRoot -Recurse -Filter *.xlsm | Where-Object { $_.Name -notlike 'MixedFormulator*' -and $_.Name -match $Filter } | Sort-Object FullName)
$log.Add("files to process: " + $files.Count); Flush

function NewXl(){
  $x = New-Object -ComObject Excel.Application
  $x.Visible=$false; $x.DisplayAlerts=$false; $x.AskToUpdateLinks=$false; $x.EnableEvents=$false
  try { $x.AutomationSecurity = 1 } catch {}
  return $x
}
# start clean: kill any stray headless Excel
Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 } | ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch {} }
Start-Sleep -Milliseconds 300
$xl = NewXl
$n = 0
foreach($f in $files){
  $n++
  $region = Split-Path (Split-Path $f.FullName -Parent) -Leaf
  $dstDir = Join-Path $LocalOut $region
  New-Item -ItemType Directory -Force -Path $dstDir | Out-Null
  $dst = Join-Path $dstDir $f.Name
  Copy-Item -LiteralPath $f.FullName -Destination $dst -Force
  $rec = ("[{0}/{1}] {2}\{3}" -f $n, $files.Count, $region, $f.Name)
  $done = $false
  $attempt = 0
  while(-not $done -and $attempt -lt 2){
    $attempt++
    $wb = $null
    try {
      # ensure the Excel instance is alive
      $alive = $false
      try { $null = $xl.Version; $alive = $true } catch { $alive = $false }
      if(-not $alive){ try { $xl.Quit() } catch {}; $xl = NewXl }
      $wb = $xl.Workbooks.Open($dst, 0, $false)
      $ws = $wb.Worksheets.Item('ModelBase')
      $preD4 = 0.0
      try { $preD4 = [double]$ws.Range('D4').Value2 } catch {}
      $old = $null
      foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $old = $c } }
      if($null -ne $old){ $wb.VBProject.VBComponents.Remove($old) }
      $wb.VBProject.VBComponents.Import($Bas) | Out-Null
      $t0 = Get-Date
      $res = $xl.Run("KiroSolveSilent")
      $secs = [math]::Round(((Get-Date)-$t0).TotalSeconds,1)
      $wb.Save()
      $wb.Close($false)
      $rec += ("  | oldD4=" + $preD4.ToString('N2',$inv) + " | " + $res + " | " + $secs + "s")
      $done = $true
    }
    catch {
      $msg = $_.Exception.Message.Split("`n")[0]
      try { if($null -ne $wb){ $wb.Close($false) } } catch {}
      try { $xl.Quit() } catch {}
      [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
      [GC]::Collect(); [GC]::WaitForPendingFinalizers()
      Start-Sleep -Milliseconds 400
      $xl = NewXl     # always rebuild after an error so the next file is unaffected
      if($attempt -ge 2){ $rec += "  | HARNESS ERROR (x$attempt): $msg"; $done = $true }
    }
  }
  $log.Add($rec); Flush
}
try { $xl.Quit() } catch {}
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
$log.Add("BATCH DONE " + (Get-Date).ToString('s')); Flush
Write-Host "BATCH COMPLETE"
