param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\demo_az.txt'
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
  $ws=$wb.Worksheets.Item('Web App Inputs'); $mb=$wb.Worksheets.Item('ModelBase')
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null

  $ws.Range('D5').Value2='Off'; $xl.Calculate()
  L("WEATHER OFF:")
  L("  ModelBase demand total (Apr, D94) = " + [string]$mb.Range('D94').Value2)
  L("  SOLVE -> " + [string]$xl.Run('KiroSolveSilent'))

  # pick the coldest year (largest sum of monthly WDD%) from the table C11:O30
  $lbl=$ws.Range('C11:C30').Value2; $val=$ws.Range('D11:O30').Value2
  $best=''; $bestSum=-1e9
  for($r=1;$r -le 20;$r++){ $s=0.0; for($m=1;$m -le 12;$m++){ $s+=[double]$val[$r,$m] }; if($s -gt $bestSum){ $bestSum=$s; $best=[string]$lbl[$r,1] } }
  $ws.Range('D5').Value2=$best; $xl.Calculate()
  L("")
  L("WEATHER ON (coldest year = $best):")
  L("  ModelBase demand total (Apr, D94) = " + [string]$mb.Range('D94').Value2)
  L("  SOLVE -> " + [string]$xl.Run('KiroSolveSilent'))

  $ws.Range('D5').Value2='Off'; $xl.Calculate()
  $wb.Save(); $wb.Close($false)
  L(""); L("DONE (restored to Off)")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
