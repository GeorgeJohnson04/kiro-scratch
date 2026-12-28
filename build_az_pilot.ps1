param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$csv = 'C:\Users\johnsong\AppData\Local\KiroBuild\wdd_region53.csv',
  [string]$bas = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$log = 'C:\Users\johnsong\AppData\Local\KiroBuild\build_az_log.txt'
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($log,$o) }
function Col([int]$n){ [string][char](64+$n) }   # 1->A ... 15->O

# ---- read weather CSV (header + 20 year rows) ----
$rows = Get-Content $csv
$yLabels = New-Object System.Collections.Generic.List[string]
$wrows   = New-Object System.Collections.Generic.List[object]
for($i=1;$i -lt $rows.Count;$i++){
  $c=$rows[$i].Split(','); if($c.Count -lt 13){continue}
  $yLabels.Add($c[0]); $wrows.Add(($c[1..12] | ForEach-Object {[double]$_}))
}
L("weather years: " + $yLabels.Count)

# ---- overlap reference (district -> models that claim it) ----
$ovl = @(
  @(5442,'AZ; CA-NV'), @(410,'CA-NV; PNW'), @(100,'CA-NV; West Rail'), @(950,'CA-NV; West Rail'),
  @(1735,'S LA; S TX'), @(5352,'UT-CO; West Rail'), @(7158,'UT-CO; West Rail'),
  @(5463,'IL-IN; MO-LA-AR'), @(5474,'East Rail; FL Spur'), @(5575,'East Rail; FL Spur'),
  @(5495,'Carolinas; GA-TN-MS-AL'), @(5496,'Carolinas; GA-TN-MS-AL'), @(5585,'East Rail; New England')
)

$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($az,0,$false)
  $xl.Calculation=-4135  # manual
  $mb=$wb.Worksheets.Item('ModelBase')
  # remove existing pilot sheet if re-running
  foreach($s in $wb.Worksheets){ if($s.Name -eq 'Web App Inputs'){ $s.Delete() } }
  $ws=$wb.Worksheets.Add([System.Reflection.Missing]::Value,$mb)  # insert after ModelBase
  $ws.Name='Web App Inputs'
  L("sheet added")

  # labels + base demand + month headers from ModelBase
  $plabels=$mb.Range('C79:C93').Value2      # 15x1
  $base   =$mb.Range('D79:O93').Value2      # 15x12
  $mlab   =$mb.Range('D78:O78').Value2      # 1x12

  # titles
  $ws.Range('C1').Value2='WEB APP FEATURE INPUTS  -  AZ PILOT'
  $ws.Range('C2').Value2='Effective demand (below) feeds the model. Default = base demand (weather Off, no delivered loads).'

  # ---- WEATHER ----
  $ws.Range('C4').Value2='WEATHER-DRIVEN DEMAND'
  $ws.Range('C5').Value2='Weather year (pick one, or Off):'
  $ws.Range('D5').Value2='Off'
  $ws.Range('C6').Value2='Cap on monthly swing (+/-):'
  $ws.Range('D6').Value2=0.4
  $ws.Range('C7').Value2='Active WDD % applied ->'
  $ws.Range('C8').Value2='Scenario \ month'
  $ws.Range('D8:O8').Value2=$mlab
  # weather table: row 10 = Off (zeros), rows 11..(10+N) = years
  $ws.Range('C10').Value2='Off'
  for($m=1;$m -le 12;$m++){ $ws.Cells(10,3+$m).Value2=0 }
  for($y=0;$y -lt $yLabels.Count;$y++){
    $r=11+$y
    $ws.Cells($r,3).Value2=[string]$yLabels[$y]
    $vec=$wrows[$y]
    for($m=1;$m -le 12;$m++){ $ws.Cells($r,3+$m).Value2=[double]$vec[$m-1] }
  }
  $lastW=10+$yLabels.Count
  # active WDD% row 7 (one formula, COLUMN()-3 => month index), clamped by D6
  $fActive='=IF($D$5="Off",0,MAX(-$D$6,MIN($D$6,INDEX($D$11:$O$' + $lastW + ',MATCH($D$5,$C$11:$C$' + $lastW + ',0),COLUMN()-3))))'
  $ws.Range('D7:O7').Formula=$fActive
  # dropdown on D5
  try{ $ws.Range('D5').Validation.Delete() }catch{}
  $ws.Range('D5').Validation.Add(3,1,1,'=$C$10:$C$' + $lastW) | Out-Null
  L("weather block done, lastW=$lastW")

  # ---- DELIVERED LOADS (rows 35..49) ----
  $ws.Range('C33').Value2='DELIVERED LOADS  (type kgal already delivered; subtracted from demand)'
  $ws.Range('D34:O34').Value2=$mlab
  $ws.Range('C35:C49').Value2=$plabels
  $ws.Range('D35:O49').Value2=0

  # ---- BASE DEMAND (rows 53..67) ----
  $ws.Range('C51').Value2='BASE DEMAND  (original, do not edit)'
  $ws.Range('D52:O52').Value2=$mlab
  $ws.Range('C53:C67').Value2=$plabels
  $ws.Range('D53:O67').Value2=$base

  # ---- EFFECTIVE DEMAND (rows 71..85) -> feeds model ----
  $ws.Range('C69').Value2='EFFECTIVE DEMAND  =  base x (1 + weather%)  -  delivered   (feeds the model)'
  $ws.Range('D70:O70').Value2=$mlab
  $ws.Range('C71:C85').Value2=$plabels
  $ws.Range('D71:O85').Formula='=MAX(0,D53*(1+D$7)-D35)'

  # ---- OVERLAP CHECK (rows 91..105) ----
  $ws.Range('C88').Value2='OVERLAPPING DEMAND CHECK  (flag only - does not change demand)'
  $ws.Range('C90').Value2='Demand point'; $ws.Range('D90').Value2='District'; $ws.Range('E90').Value2='Shared with (other models)'
  $ws.Range('C91:C105').Formula='=ModelBase!C79'
  $ws.Range('D91:D105').Formula='=IFERROR(VALUE(LEFT(C91,FIND("-",C91&"-")-1)),"")'
  $ws.Range('E91:E105').Formula='=IFERROR(VLOOKUP(D91,$H$91:$I$120,2,FALSE),"")'
  # overlap reference table H:I
  $ws.Range('H90').Value2='ref district'; $ws.Range('I90').Value2='ref models'
  for($k=0;$k -lt $ovl.Count;$k++){ $ws.Cells(91+$k,8).Value2=[double]$ovl[$k][0]; $ws.Cells(91+$k,9).Value2=[string]$ovl[$k][1] }
  L("blocks written")

  # ---- rewire ModelBase D79:O93 -> effective demand (cell by cell, hidden-safe) ----
  for($i=0;$i -lt 15;$i++){ for($p=0;$p -lt 12;$p++){
    $c=Col(4+$p)
    $mb.Cells(79+$i,4+$p).Formula = "='Web App Inputs'!" + $c + (71+$i)
  }}
  L("demand rewired")

  # widen label column for readability
  $ws.Columns('C').ColumnWidth=26

  # ---- import KiroSolver ----
  foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
  $wb.VBProject.VBComponents.Import($bas) | Out-Null
  L("KiroSolver imported")

  $xl.Calculation=-4105  # auto
  $wb.Save()
  $wb.Close($false)
  L("SAVED OK")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
