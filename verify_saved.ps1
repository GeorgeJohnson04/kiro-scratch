param([string]$Path, [string]$ResultFile)
$ErrorActionPreference='Stop'
$out = New-Object System.Collections.Generic.List[string]
function Flush(){ [System.IO.File]::WriteAllLines($ResultFile, $out) }
$out.Add("VERIFY " + (Split-Path $Path -Leaf)); Flush
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 1 } catch {}
$wb=$null
try {
  $wb = $xl.Workbooks.Open($Path, 0, $false)
  $comps=@(); foreach($c in $wb.VBProject.VBComponents){ $comps += ($c.Name + "(t" + $c.Type + ")") }
  $out.Add("VBComponents: " + ($comps -join ", ")); Flush
  $ws = $wb.Worksheets.Item('ModelBase')
  $out.Add("saved D4 in file = " + ([double]$ws.Range('D4').Value2).ToString('N2')); Flush
  # run the EMBEDDED module (no import)
  $res = $xl.Run("KiroSolveSilent")
  $out.Add("re-run embedded: " + $res); Flush
  $out.Add("D4 after re-run = " + ([double]$ws.Range('D4').Value2).ToString('N2')); Flush
  $wb.Close($false)
  $out.Add("DONE"); Flush
}
catch { $out.Add("ERROR: " + ($_ | Out-String)); Flush }
finally { if($null -ne $wb){ try{$wb.Close($false)}catch{} }; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
