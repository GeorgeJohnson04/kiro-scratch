$ErrorActionPreference = 'Continue'
$src = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models\Rockies\MT-WY 26-27 Working.xlsm'
$cpy = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\Rockies\MT-WY 26-27 Working.xlsm'
$log = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\_kiro_scratch\diag.txt'
$o = New-Object System.Collections.Generic.List[string]
$o.Add("src exists: " + (Test-Path -LiteralPath $src))
$o.Add("cpy exists: " + (Test-Path -LiteralPath $cpy))
try { $fi = Get-Item -LiteralPath $cpy; $o.Add("cpy size: " + $fi.Length + " attrs: " + $fi.Attributes) } catch { $o.Add("cpy stat err: " + $_.Exception.Message) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity=3 } catch {}
foreach($pair in @(@('SRC-ro',$src,$true),@('CPY-ro',$cpy,$true),@('CPY-rw',$cpy,$false))){
  $tag=$pair[0]; $path=$pair[1]; $ro=-not $pair[2]
  try {
    $wb = $xl.Workbooks.Open($path, 0, $pair[2])
    $o.Add("$tag OPEN ok  sheets=" + $wb.Worksheets.Count + " readonly=" + $wb.ReadOnly)
    $wb.Close($false)
  } catch {
    $o.Add("$tag FAIL " + $_.Exception.Message.Split("`n")[0])
  }
}
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
[System.IO.File]::WriteAllLines($log, $o)
Write-Host "diag done"
