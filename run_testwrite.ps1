param(
  [string]$Path = 'C:\Users\johnsong\AppData\Local\KiroBuild\out\South\NM-W TX 26-27 Working.xlsm',
  [string]$Bas  = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\_kiro_scratch\KiroSolver.bas',
  [string]$Out  = 'C:\Users\johnsong\AppData\Local\KiroBuild\testwrite.txt'
)
$ErrorActionPreference='Stop'
$o = New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($Out,$o) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 1 } catch {}
$wb=$null
try {
  $wb = $xl.Workbooks.Open($Path,0,$false)
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($Bas) | Out-Null
  L("imported")
  $r = $xl.Run("KiroTestWrite")
  L("KiroTestWrite => " + $r)
  $wb.Close($false)
}
catch { L("ERR: " + ($_ | Out-String)) }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
