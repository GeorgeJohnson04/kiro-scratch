$ErrorActionPreference='Stop'
$out='C:\Users\johnsong\AppData\Local\KiroBuild\probe_demand.txt'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($out,$o) }
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$tests=@(
  @('S LA','c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\South\S LA 26-27 Working.xlsm','D59','E59','D60'),
  @('Carolinas','c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\Southeast\Carolinas 26-27 Working.xlsm','D99','E99','D100')
)
foreach($t in $tests){
  $wb=$null
  try{
    L('=== '+$t[0]+' demand input cells ===')
    $wb=$xl.Workbooks.Open($t[1],0,$true)
    $mb=$wb.Worksheets.Item('ModelBase')
    foreach($addr in $t[2..4]){
      $c=$mb.Range($addr)
      L('  '+$addr+'  formula="'+([string]$c.Formula)+'"   value='+([string]$c.Value2)+'   hasFormula='+$c.HasFormula)
    }
    $wb.Close($false)
  } catch { L('  ERR '+($_|Out-String)); if($wb){try{$wb.Close($false)}catch{}} }
}
try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null
L('DONE')
