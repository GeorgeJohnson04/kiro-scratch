param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\verify_landing_az.txt'
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($out,$o) }
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($az,0,$false)
  $names=@(); foreach($s in $wb.Worksheets){ $names+=$s.Name }
  L("tab order: " + ($names -join ' | '))
  $sh=$wb.Worksheets.Item('Start Here')
  L("Start Here: shapes=" + $sh.Shapes.Count)
  $tc=0; foreach($s in $wb.Worksheets){ try{ $tc+=$s.Comments.Count }catch{} }
  L("total cell comments left: $tc")
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null
  L("solve check: " + [string]$xl.Run('KiroSolveSilent'))
  $wb.Close($false)
  L("DONE (no save)")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
