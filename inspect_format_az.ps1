param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ_redesigned.xlsm',
  [string]$pristine = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\West\AZ 26-27 Working.xlsm',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\inspect_format_az.txt'
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($out,$o) }
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
function Dump($label,$path){
  $wb=$xl.Workbooks.Open($path,0,$true)
  L("===== $label =====")
  $mb=$wb.Worksheets.Item('ModelBase')
  try{ $mb.Activate(); L("  gridlines=" + $xl.ActiveWindow.DisplayGridlines + " freezePanes=" + $xl.ActiveWindow.FreezePanes + " splitRow=" + $xl.ActiveWindow.SplitRow + " splitCol=" + $xl.ActiveWindow.SplitColumn) }catch{ L("  window props n/a") }
  foreach($a in @('C4','D4','C6','C7','C24','C78','C79','D79','C94','D94')){
    $c=$mb.Range($a)
    L(("  {0}: font='{1}' sz={2} bold={3} fontColor={4} fill={5} numFmt='{6}'" -f $a,$c.Font.Name,$c.Font.Size,$c.Font.Bold,$c.Font.Color,$c.Interior.Color,$c.NumberFormat))
  }
  $w=@(); foreach($col in @('A','B','C','D','R')){ $w+=($col + '=' + [math]::Round([double]$mb.Columns($col).ColumnWidth,1)) }
  L("  col widths: " + ($w -join ' '))
  $tabs=@(); foreach($s in $wb.Worksheets){ $tc='none'; try{ if($s.Tab.Color){$tc=[string]$s.Tab.Color} }catch{}; $tabs+=($s.Name+':'+$tc) }
  L("  tab colors: " + ($tabs -join ' | '))
  $wb.Close($false)
}
try{
  Dump 'REDESIGNED (yours)' $az
  Dump 'PRISTINE (original source)' $pristine
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
