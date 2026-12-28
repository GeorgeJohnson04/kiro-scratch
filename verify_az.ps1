param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\verify_az.txt'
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
  $xl.Calculate()
  L("=== DEFAULT (weather Off, delivered 0) ===")
  L("D5 pick = " + [string]$ws.Range('D5').Value2)
  L("Active% Apr (D7) = " + [string]$ws.Range('D7').Value2 + "  (expect 0)")
  L("Base D53 = " + [string]$ws.Range('D53').Value2 + " | Effective D71 = " + [string]$ws.Range('D71').Value2 + "  (expect equal)")
  L("ModelBase D79 formula = " + [string]$mb.Range('D79').Formula + " value=" + [string]$mb.Range('D79').Value2)
  L("--- overlap flags (non-empty = shared) ---")
  for($r=91;$r -le 105;$r++){
    $e=[string]$ws.Cells($r,5).Value2
    if($e.Trim().Length -gt 0){ L("  " + [string]$ws.Cells($r,3).Value2 + "  district=" + [string]$ws.Cells($r,4).Value2 + "  -> " + $e) }
  }
  # run the solver at default
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null
  L("SOLVE (default): " + [string]$xl.Run('KiroSolveSilent'))

  L("=== WEATHER ON ===")
  $yr=[string]$ws.Range('C11').Value2
  $ws.Range('D5').Value2=$yr; $xl.Calculate()
  L("picked year = $yr ; Active% Apr (D7) = " + [string]$ws.Range('D7').Value2)
  L("Effective D71 = " + [string]$ws.Range('D71').Value2 + "  (base was " + [string]$ws.Range('D53').Value2 + ")")

  L("=== DELIVERED LOAD test (D35 = 25 on weather-on) ===")
  $ws.Range('D35').Value2=25; $xl.Calculate()
  L("Effective D71 = " + [string]$ws.Range('D71').Value2 + "  (should be weather value minus 25, floored at 0)")

  # restore defaults and save
  $ws.Range('D5').Value2='Off'; $ws.Range('D35').Value2=0; $xl.Calculate()
  L("restored: Active% Apr = " + [string]$ws.Range('D7').Value2 + " ; Effective D71 = " + [string]$ws.Range('D71').Value2)
  $wb.Save(); $wb.Close($false)
  L("DONE")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
