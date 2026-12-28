param(
  [string]$Path = 'C:\Users\johnsong\AppData\Local\KiroBuild\out\South\NM-W TX 26-27 Working.xlsm',
  [string]$Out  = 'C:\Users\johnsong\AppData\Local\KiroBuild\diag_write.txt'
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
  L("sheet protected contents = " + $ws.ProtectContents)
  L("sheet protected = " + $ws.ProtectionMode)
  foreach($addr in @('D272','E272','E274','R272','R35','D254','AF255','AT255','D60')){
    $c = $ws.Range($addr)
    $hf = $c.HasFormula
    $lk = $c.Locked
    $mg = $c.MergeCells
    $fm = ''
    try { $fm = [string]$c.Formula } catch {}
    $vv = ''
    try { $vv = [string]$c.Value2 } catch {}
    L(("{0}: hasFormula={1} locked={2} merged={3} val='{4}' formula='{5}'" -f $addr,$hf,$lk,$mg,$vv,$fm))
  }
  # direct single-cell write test (ship cell E274 and a perc cell R35)
  L("--- direct write test ---")
  try { $ws.Range('E274').Value2 = 123.45; L("wrote E274=123.45, readback=" + [string]$ws.Range('E274').Value2) } catch { L("E274 write ERROR: " + $_.Exception.Message) }
  try { $ws.Range('R35').Value2  = 0.321;  L("wrote R35=0.321, readback="  + [string]$ws.Range('R35').Value2)  } catch { L("R35 write ERROR: "  + $_.Exception.Message) }
  # array write test to a 3x2 sub-block of the ship area
  L("--- array write test to D272:E274 (3x2) ---")
  $arr = New-Object 'object[,]' 3,2
  $arr[0,0]=1; $arr[0,1]=2; $arr[1,0]=3; $arr[1,1]=4; $arr[2,0]=5; $arr[2,1]=6
  try {
    $ws.Range('D272:E274').Value2 = $arr
    $rb = $ws.Range('D272:E274').Value2
    L("array write OK, readback D272=" + [string]$rb[1,1] + " E274=" + [string]$rb[3,2])
  } catch { L("array write ERROR: " + $_.Exception.Message) }
  $wb.Close($false)
}
catch { L("FATAL: " + ($_ | Out-String)) }
finally {
  if($null -ne $wb){ try { $wb.Close($false) } catch {} }
  try { $xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
