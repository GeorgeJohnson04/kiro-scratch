$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\verify_button.txt'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($out,$o) }
# local post-edit copies are byte-identical to what was copied back to OneDrive
$work='C:\Users\johnsong\AppData\Local\KiroBuild\btn'
$check = @(
  'AZ 26-27 Working.xlsm',
  'Carolinas 26-27 Working.xlsm',
  'S LA 26-27 Working.xlsm',
  'New England 26-27 Working.xlsm',
  'Alaska 26-27 Baseline.xlsm'
)
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$solveDone=$false
foreach($n in $check){
  $p=Join-Path $work $n
  $wb=$null
  try{
    L('=== ' + $n + ' ===')
    if(-not (Test-Path $p)){ L('  (local copy missing)'); continue }
    # first file: open read-write to actually run the macro; others read-only
    $ro = $solveDone
    $wb=$xl.Workbooks.Open($p,0,$ro)
    $mb=$wb.Worksheets.Item('ModelBase')
    $vc=@(); foreach($c in $wb.VBProject.VBComponents){ $vc+=$c.Name }
    L('  KiroSolver present: ' + ($vc -contains 'KiroSolver'))
    foreach($b in @($mb.Buttons())){ L('  button: text="'+[string]$b.Text+'" onAction="'+[string]$b.OnAction+'" name="'+[string]$b.Name+'"') }
    if(-not $solveDone){
      try{ $st=[string]$xl.Run('KiroSolveSilent'); L('  SOLVE (proves macro wired): ' + $st); $solveDone=$true }
      catch{ L('  SOLVE ERR: ' + $_.Exception.Message) }
    }
    $wb.Close($false)
  } catch { L('  ERR: '+($_|Out-String)); if($wb){try{$wb.Close($false)}catch{}} }
}
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
