param(
  [string]$Path,
  [string]$Bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\_kiro_scratch\KiroSolver.bas',
  [string]$ResultFile,
  [switch]$Save
)
$ErrorActionPreference='Stop'
$out = New-Object System.Collections.Generic.List[string]
function Flush(){ [System.IO.File]::WriteAllLines($ResultFile, $out) }
$out.Add("START " + (Get-Date).ToString('s') + " " + (Split-Path $Path -Leaf)); Flush

$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 1 } catch {}   # enable macros
$wb=$null
try {
  $wb = $xl.Workbooks.Open($Path, 0, $false)
  $out.Add("opened"); Flush
  # remove any prior KiroSolver module
  $toRemove=$null
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $toRemove=$c } }
  if($null -ne $toRemove){ $wb.VBProject.VBComponents.Remove($toRemove); $out.Add("removed old KiroSolver") }
  $wb.VBProject.VBComponents.Import($Bas) | Out-Null
  $out.Add("imported KiroSolver"); Flush
  try {
    $ping = $xl.Run("KiroPing")
    $out.Add("PING: " + $ping); Flush
  } catch {
    $out.Add("PING FAILED (compile error likely): " + $_.Exception.Message); Flush
    throw
  }
  $t0=Get-Date
  $res = $xl.Run("KiroSolveSilent")
  $secs = ((Get-Date)-$t0).TotalSeconds
  $out.Add("RESULT: " + $res)
  $out.Add("run seconds: " + [math]::Round($secs,1)); Flush
  if($Save){
    $wb.Save()
    $out.Add("SAVED"); Flush
  }
  $wb.Close($false)
  $out.Add("DONE"); Flush
}
catch { $out.Add("ERROR: " + ($_ | Out-String)); if($null -ne $_.Exception.InnerException){ $out.Add("INNER: "+$_.Exception.InnerException.Message) }; Flush }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
