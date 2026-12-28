param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\add_button_az.txt'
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
  $ws=$wb.Worksheets.Item('ModelBase')
  # remove a prior Solve button if present (match by text), without touching other shapes
  foreach($b in @($ws.Buttons())){ try{ if([string]$b.Text -like 'Solve*'){ $b.Delete() } }catch{} }
  # place near top-left (cols A:B are empty on ModelBase); anchor to A1
  $a1=$ws.Range('A1')
  $btn=$ws.Buttons().Add([double]$a1.Left, [double]$a1.Top, 140, 34)
  $btn.Text='Solve Model'
  $btn.OnAction='SolveModel'
  $btn.Name='btnSolveModel'
  L("button added: " + $btn.Name + " text='" + [string]$btn.Text + "' onAction='" + [string]$btn.OnAction + "'")
  $wb.Save(); $wb.Close($false)
  L("SAVED")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
