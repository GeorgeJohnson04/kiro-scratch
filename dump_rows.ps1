param(
  [string]$Path = 'C:\Users\johnsong\AppData\Local\KiroBuild\out\South\NM-W TX 26-27 Working.xlsm',
  [string]$Out  = 'C:\Users\johnsong\AppData\Local\KiroBuild\dump_rows.txt'
)
$ErrorActionPreference='Stop'
$o = New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($Out,$o) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity = 1 } catch {}
$wb=$null
try {
  $wb = $xl.Workbooks.Open($Path,0,$false)
  $ws = $wb.Worksheets.Item('ModelBase')
  function Cell($a){
    $c = $ws.Range($a)
    $hf = $c.HasFormula
    $v = ''
    try { $v = [string]$c.Value2 } catch {}
    $f = ''
    try { $f = [string]$c.Formula } catch {}
    if($hf){ return "F{" + $f + "}" } else { return "'" + $v + "'" }
  }
  L("row | A | B | C | D(ship col1) | E(ship col2) | F")
  for($r=270; $r -le 295; $r++){
    $line = "$r | " + (Cell("A$r")) + " | " + (Cell("B$r")) + " | " + (Cell("C$r")) + " | " + (Cell("D$r")) + " | " + (Cell("E$r")) + " | " + (Cell("F$r"))
    L($line)
  }
  L("--- check row heights / hidden for 272..291 ---")
  for($r=272; $r -le 291; $r++){
    $rw = $ws.Rows($r)
    L("row $r hidden=" + $rw.Hidden + " height=" + [math]::Round([double]$rw.RowHeight,1))
  }
  $wb.Close($false)
}
catch { L("FATAL: " + ($_ | Out-String)) }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
