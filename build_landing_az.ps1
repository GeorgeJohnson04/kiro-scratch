param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$imgDir = 'C:\Users\johnsong\AppData\Local\KiroBuild\landing_img',
  [string]$area = 'AZ',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\build_landing_az.txt'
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
  # drop existing landing page if re-running
  foreach($s in $wb.Worksheets){ if($s.Name -eq 'Start Here'){ $s.Delete() } }
  $ws=$wb.Worksheets.Add($wb.Worksheets.Item(1))   # insert as first tab
  $ws.Name='Start Here'
  try{ $ws.Tab.Color = [int]((0) + (112*256) + (192*65536)) }catch{}  # blue-ish
  $ws.Cells.Interior.Color = 16777215  # white
  $ws.Range('A1').ColumnWidth = 2

  $ws.Range('B2').Value2 = "$area SUPPLY MODEL  -  START HERE"
  $ws.Range('B2').Font.Size=22; $ws.Range('B2').Font.Bold=$true; $ws.Range('B2').Font.Color=[int]((31)+(78*256)+(121*65536))
  $ws.Range('B3').Value2 = 'New here? This page shows how to run the model, where everything lives, and the new options. Three steps below.'
  $ws.Range('B3').Font.Size=11; $ws.Range('B3').Font.Italic=$true; $ws.Range('B3').Font.Color=[int]((90)+(90*256)+(90*65536))

  function AddImg($file,[single]$top,[single]$w){
    $p=Join-Path $imgDir $file
    $h=$w  # placeholder
    # native size to keep aspect
    $img=[System.Drawing.Image]::FromFile($p); $nw=$img.Width; $nh=$img.Height; $img.Dispose()
    $h=[single]($w*$nh/$nw)
    $sh=$ws.Shapes.AddPicture($p,$false,$true,[single]18,[single]$top,[single]$w,[single]$h)
    return $top + $h + 18
  }
  Add-Type -AssemblyName System.Drawing
  $top=60.0; $wimg=700.0
  $top=AddImg 'land_run.png' $top $wimg
  $top=AddImg 'land_map.png' $top $wimg
  $top=AddImg 'land_web.png' $top $wimg
  L("images placed, bottom top=$top")

  # footer note cell well below images
  $frow=[int]([math]::Ceiling($top/15))+3
  $ws.Cells($frow,2).Value2 = 'Questions? The solver is the KiroSolver module (Alt+F11). Blank freight cell = closed lane; 0 = a usable (delivered) lane.'
  $ws.Cells($frow,2).Font.Italic=$true; $ws.Cells($frow,2).Font.Color=[int]((90)+(90*256)+(90*65536))

  try{ $ws.Activate(); $xl.ActiveWindow.DisplayGridlines=$false }catch{ L('gridlines toggle skipped') }

  # ---- clean up manager notes: delete cell comments on Scenarios (and any sheet) ----
  $delC=0
  foreach($s in $wb.Worksheets){
    try{ foreach($cm in @($s.Comments)){ try{ $cm.Delete(); $delC++ }catch{} } }catch{}
  }
  L("comments removed: $delC")

  $wb.Worksheets.Item('Start Here').Activate()
  $wb.Save(); $wb.Close($false)
  L("SAVED")
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
