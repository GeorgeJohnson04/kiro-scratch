param(
  [string]$root = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output',
  [string]$out  = 'C:\Users\johnsong\AppData\Local\KiroBuild\inspect_buttons.txt'
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($out,$o) }
function D($v){ if($v -is [array]){ $v=$v[0] }; try{ return [math]::Round([double]$v,0) }catch{ return $v } }
$samples = @(
  "$root\West\AZ 26-27 Working.xlsm",
  "$root\South\S LA 26-27 Working.xlsm",
  "$root\Southeast\Carolinas 26-27 Working.xlsm",
  "$root\Alaska\GJ Alaska 26-27 Working.xlsm",
  "$root\Midwest\IL-IN 26-27 Baseline.xlsm"
)
L('RUNID ' + (Get-Date -Format 'HH:mm:ss'))
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
foreach($f in $samples){
  $wb=$null
  try{
    L('=================================================================')
    L('FILE: ' + (Split-Path $f -Leaf))
    if(-not (Test-Path $f)){ L('  (missing)'); continue }
    $wb=$xl.Workbooks.Open($f,0,$true)
    $vc=@(); foreach($c in $wb.VBProject.VBComponents){ $vc+=$c.Name }
    L('  KiroSolver present: ' + ($vc -contains 'KiroSolver') + '   VB modules: ' + ($vc -join ', '))
    $mb=$null; try{ $mb=$wb.Worksheets.Item('ModelBase') }catch{}
    if($null -eq $mb){ L('  !! no ModelBase'); $wb.Close($false); continue }
    try{ $mb.Activate(); L('  gridlines=' + $xl.ActiveWindow.DisplayGridlines) }catch{}
    # Forms buttons
    $nb=0
    try{ foreach($b in @($mb.Buttons())){ $nb++; L(('  BUTTON name="{0}" text="{1}" onAction="{2}" left={3} top={4} w={5} h={6}' -f [string]$b.Name,[string]$b.Text,[string]$b.OnAction,(D $b.Left),(D $b.Top),(D $b.Width),(D $b.Height))) } }catch{ L('  (Buttons read err: '+$_.Exception.Message+')') }
    L('  forms-button count: ' + $nb)
    # All shapes (name/type/pos) - no TextFrame access
    try{
      $ns=$mb.Shapes.Count
      L('  shapes count: ' + $ns)
      for($i=1;$i -le $ns;$i++){
        $sh=$mb.Shapes.Item($i)
        $tp=''; try{$tp=[string]$sh.Type}catch{}
        $ol=''; try{$ol=[string]$sh.OnAction}catch{}
        L(('    shape[{0}] name="{1}" type={2} left={3} top={4} w={5} h={6} onAction="{7}"' -f $i,[string]$sh.Name,$tp,(D $sh.Left),(D $sh.Top),(D $sh.Width),(D $sh.Height),$ol))
      }
    }catch{ L('  (shapes read err: '+$_.Exception.Message+')') }
    # data presence near top-left (A1:C4) and the typical button anchor cell geometry
    try{
      $a1=$mb.Range('A1'); L(('  A1 left={0} top={1}  col A width~{2}  row1 height~{3}' -f (D $a1.Left),(D $a1.Top),(D $mb.Columns(1).Width),(D $mb.Rows(1).Height)))
      $vals=@(); foreach($addr in 'A1','B1','C1','A2','A3','C4'){ $vals += ($addr+'="'+[string]$mb.Range($addr).Value2+'"') }
      L('  top-left values: ' + ($vals -join ' '))
    }catch{ L('  (cell probe err)') }
    $wb.Close($false)
  }
  catch{ L('  ERR: ' + ($_ | Out-String)); if($wb){ try{$wb.Close($false)}catch{} } }
}
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
