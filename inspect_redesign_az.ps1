param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ_redesigned.xlsm',
  [string]$bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\inspect_redesign_az.txt'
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
  $names=@(); foreach($s in $wb.Worksheets){ $names+=($s.Name + '(' + $s.Visible + ')') }
  L("tabs: " + ($names -join ' | '))
  $vc=@(); foreach($c in $wb.VBProject.VBComponents){ $vc+=$c.Name }
  L("VB modules: " + ($vc -join ', '))
  function NameRT($n){ $r='<none>'; try{ $t=[string]$wb.Names.Item($n).RefersTo; if($t){$r=$t} }catch{}; return $r }
  foreach($n in @('solver_adj','solver_num','solver_opt','Period1_p_Contract','Period1_p_Price','Period1_p_Trans_Cost','Period1_p_Perc')){
    L(("name {0} = {1}" -f $n,(NameRT $n)))
  }
  $hasWAI=$false; foreach($s in $wb.Worksheets){ if($s.Name -eq 'Web App Inputs'){ $hasWAI=$true } }
  L("Web App Inputs tab present: $hasWAI")
  try{ $mb=$wb.Worksheets.Item('ModelBase'); L("ModelBase!D79 formula=" + [string]$mb.Range('D79').Formula + " value=" + [string]$mb.Range('D79').Value2) }catch{ L('no ModelBase!D79') }
  try{ foreach($b in @($mb.Buttons())){ L("  button: name='" + [string]$b.Name + "' text='" + [string]$b.Text + "' onAction='" + [string]$b.OnAction + "'") } }catch{ L('buttons read err') }
  # test solve with fresh module
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null
  L("SOLVE: " + [string]$xl.Run('KiroSolveSilent'))
  $wb.Close($false)
  L("DONE")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
