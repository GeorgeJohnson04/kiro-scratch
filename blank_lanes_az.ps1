param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\blank_lanes_az.txt'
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
  $mb=$wb.Worksheets.Item('ModelBase')
  function NameRT($n){ $r=''; try{$r=[string]$wb.Names.Item($n).RefersTo}catch{}; if(-not $r){try{$r=[string]$mb.Names.Item($n).RefersTo}catch{}}; return $r }
  function A1($s){ $a=$s.TrimStart('='); if($a -match '!'){ $a=$a.Split('!')[1] }; return $a }
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null
  $xl.Calculate()

  L("BEFORE (1,000 = do-not-choose lanes): " + [string]$xl.Run('KiroSolveSilent'))

  # blank every freight cell equal to 1000 across all 12 period transport matrices; leave 0 (delivered) and real rates
  $blank=0; $zero=0; $tot=0; $perP=@()
  for($p=1;$p -le 12;$p++){
    $rt=NameRT ("Period" + $p + "_p_Trans_Cost"); if(-not $rt){ continue }
    $rng=$mb.Range((A1 $rt)); $nr=$rng.Rows.Count; $nc=$rng.Columns.Count
    $pb=0
    for($r=1;$r -le $nr;$r++){ for($c=1;$c -le $nc;$c++){
      $cell=$rng.Cells($r,$c); $v=$cell.Value2; $tot++
      if($v -is [double]){
        if([math]::Abs($v-1000) -lt 0.0001){ $cell.ClearContents(); $blank++; $pb++ }
        elseif([math]::Abs($v) -lt 1e-9){ $zero++ }
      }
    }}
    $perP += $pb
  }
  L("transport cells scanned: $tot | blanked (were 1000): $blank | left as delivered (freight 0): $zero")
  L("blanked per period (Apr..Mar): " + ($perP -join ', '))
  $xl.Calculate()

  L("AFTER (do-not-choose lanes now blank): " + [string]$xl.Run('KiroSolveSilent'))

  $wb.Save(); $wb.Close($false)
  L("SAVED")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
