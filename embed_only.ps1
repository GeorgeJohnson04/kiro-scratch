param(
  [string]$SrcRoot = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models',
  [string]$LocalOut = 'C:\Users\johnsong\AppData\Local\KiroBuild\out',
  [string]$Bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\_kiro_scratch\KiroSolver.bas',
  [string]$Summary = 'C:\Users\johnsong\AppData\Local\KiroBuild\embed_summary.txt'
)
# Embeds the KiroSolver module into each model WITHOUT running the solve.
# Lightweight (open -> import -> save), so it avoids the heavy solve that
# destabilises COM on the largest workbook. Resumable: skips files already done.
$ErrorActionPreference='Stop'
$log = New-Object System.Collections.Generic.List[string]
function Flush(){ [System.IO.File]::WriteAllLines($Summary,$log) }
$log.Add("EMBED START " + (Get-Date).ToString('s')); Flush
# process New England (biggest) LAST so a problem there doesn't block the rest
$files = @(Get-ChildItem -Path $SrcRoot -Recurse -Filter *.xlsm |
  Where-Object { $_.Name -notlike 'MixedFormulator*' } |
  Sort-Object @{e={ [int]($_.Directory.Name -eq 'New England') }}, FullName)
$log.Add("files: " + $files.Count); Flush
function NewXl(){ $x=New-Object -ComObject Excel.Application; $x.Visible=$false;$x.DisplayAlerts=$false;$x.AskToUpdateLinks=$false;$x.EnableEvents=$false; try{$x.AutomationSecurity=1}catch{}; return $x }
Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 } | ForEach-Object { try{Stop-Process -Id $_.Id -Force}catch{} }
Start-Sleep -Milliseconds 300
$xl = NewXl
$n=0
foreach($f in $files){
  $n++
  $region = Split-Path (Split-Path $f.FullName -Parent) -Leaf
  $dstDir = Join-Path $LocalOut $region
  New-Item -ItemType Directory -Force -Path $dstDir | Out-Null
  $dst = Join-Path $dstDir $f.Name
  $rec = "[{0}/{1}] {2}\{3}" -f $n,$files.Count,$region,$f.Name
  $done=$false; $attempt=0
  while(-not $done -and $attempt -lt 2){
    $attempt++
    $wb=$null
    try{
      $alive=$false; try{ $null=$xl.Version; $alive=$true }catch{ $alive=$false }
      if(-not $alive){ try{$xl.Quit()}catch{}; $xl=NewXl }
      Copy-Item -LiteralPath $f.FullName -Destination $dst -Force
      $wb=$xl.Workbooks.Open($dst,0,$false)
      $old=$null
      foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $old=$c } }
      if($null -ne $old){ $wb.VBProject.VBComponents.Remove($old) }
      $wb.VBProject.VBComponents.Import($Bas) | Out-Null
      $wb.Save(); $wb.Close($false)
      $rec += "  | embedded OK"; $done=$true
    } catch {
      $msg=$_.Exception.Message.Split("`n")[0]
      try{ if($null -ne $wb){ $wb.Close($false) } }catch{}
      try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
      [GC]::Collect(); Start-Sleep -Milliseconds 300; $xl=NewXl
      if($attempt -ge 2){ $rec += "  | ERROR: $msg"; $done=$true }
    }
  }
  $log.Add($rec); Flush
}
try{$xl.Quit()}catch{}
$log.Add("EMBED DONE " + (Get-Date).ToString('s')); Flush
