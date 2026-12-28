$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
$dir='C:\Users\johnsong\AppData\Local\KiroBuild\landing_img'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
function C([int]$r,[int]$g,[int]$b){ [System.Drawing.Color]::FromArgb($r,$g,$b) }
$ink=C 33 33 33; $sub=C 90 90 90; $blue=C 0 112 192; $green=C 46 125 50; $amber=C 245 124 0; $bd=C 180 180 180; $lt=C 245 247 250; $hdr=C 31 78 121
$white=[System.Drawing.Color]::White
function Fnt([single]$s,$st='Regular'){ New-Object System.Drawing.Font('Segoe UI',[single]$s,[Enum]::Parse([System.Drawing.FontStyle],$st)) }
function Br($c){ New-Object System.Drawing.SolidBrush($c) }
function Pn($c,[single]$w){ New-Object System.Drawing.Pen($c,[single]$w) }
function NewG([int]$w,[int]$h){ $b=New-Object System.Drawing.Bitmap($w,$h); $g=[System.Drawing.Graphics]::FromImage($b); $g.SmoothingMode='AntiAlias'; $g.TextRenderingHint='ClearTypeGridFit'; $g.Clear($white); ,@($b,$g) }
function T($g,$s,$f,$c,[single]$x,[single]$y){ $g.DrawString($s,$f,(Br $c),[single]$x,[single]$y) }
function Box($g,[single]$x,[single]$y,[single]$w,[single]$h,$fill,$border,[single]$bw=1.5){ if($fill){$g.FillRectangle((Br $fill),$x,$y,$w,$h)}; if($border){$g.DrawRectangle((Pn $border $bw),$x,$y,$w,$h)} }
function Save($a,$n){ $a[1].Dispose(); $a[0].Save((Join-Path $dir $n),[System.Drawing.Imaging.ImageFormat]::Png); $a[0].Dispose() }
$arrow=New-Object System.Drawing.Drawing2D.AdjustableArrowCap(5,5)

# ---- land_run ----
$a=NewG 1000 360; $g=$a[1]
Box $g 0 0 1000 52 $hdr $null; T $g '1.  Run the model' (Fnt 20 'Bold') $white 24 10
T $g 'On the ModelBase tab, click the button:' (Fnt 13) $ink 30 78
Box $g 30 112 190 48 (C 225 225 225) (C 120 120 120) 1.5; T $g 'Solve Model' (Fnt 14 'Bold') $ink 70 124
T $g 'or press' (Fnt 13) $ink 240 100
T $g 'Ctrl + Shift + K' (Fnt 18 'Bold') $blue 240 124
$pa=Pn $blue 3; $pa.CustomEndCap=$arrow; $g.DrawLine($pa,470,136,540,136)
# popups
Box $g 560 80 410 80 $white $bd 1.5; Box $g 560 80 410 26 $blue $null; T $g 'Kiro Solver' (Fnt 10 'Bold') $white 570 83
$g.FillEllipse((Br $blue),574,118,26,26); T $g 'i' (Fnt 13 'Bold') $white 583 120
T $g 'KIRO OPTIMAL.  Cost = 3,275,136   verified OK' (Fnt 11 'Bold') $green 612 118
Box $g 560 180 410 86 $white $bd 1.5; Box $g 560 180 410 26 $blue $null; T $g 'Kiro Solver' (Fnt 10 'Bold') $white 570 183
$g.FillEllipse((Br $amber),574,220,26,26); T $g '!' (Fnt 13 'Bold') $white 584 222
T $g 'KIRO: INFEASIBLE - short 399 kgal.' (Fnt 11 'Bold') $ink 612 212
T $g 'Nothing changed; your inputs are kept.' (Fnt 10) $sub 612 236
T $g 'A green result fills the plan into the sheet. An infeasible result just tells you demand cannot be met with' (Fnt 10) $sub 30 300
T $g 'the current inputs - fix the inputs and run again.' (Fnt 10) $sub 30 320
Save $a 'land_run.png'

# ---- land_map ----
$a=NewG 1000 600; $g=$a[1]
Box $g 0 0 1000 52 $hdr $null; T $g '2.  What is on each tab' (Fnt 20 'Bold') $white 24 10
$rows=@(
 @('Start Here','this guide - read me first',$blue),
 @('ModelBase','the model + the Solve Model button; type your inputs here',$green),
 @('Web App Inputs','weather year, delivered loads, and the overlap check',$green),
 @('Output Propane','the plan and charts after you solve',$blue),
 @('KPICost Propane','cost breakdown / KPIs',$blue),
 @('Inventory','inventory detail by month',$blue),
 @('Model Parameters','behind-the-scenes settings - rarely touched',$sub),
 @('Scenarios','save & compare runs (optional)',$sub),
 @('Area Overview','one-page summary',$sub) )
$y=74
foreach($r in $rows){
  Box $g 30 $y 210 40 $lt $bd 1; Box $g 30 $y 8 40 $r[2] $null
  T $g $r[0] (Fnt 12 'Bold') $ink 48 ($y+9)
  T $g $r[1] (Fnt 12) $sub 260 ($y+9)
  $y+=50
}
Save $a 'land_map.png'

# ---- land_web ----
$a=NewG 1000 430; $g=$a[1]
Box $g 0 0 1000 52 $hdr $null; T $g '3.  New options - the "Web App Inputs" tab' (Fnt 19 'Bold') $white 24 11
$cards=@(
 @('Weather year','Pick a historical winter from the dropdown (or Off). Demand scales by that year''s warmth/cold, capped at +/-40%.',$blue),
 @('Delivered loads','Type kgal already delivered to a plant; it is subtracted from that plant''s demand.',$green),
 @('Overlap check','Flags any demand point also counted in another area model (e.g. Lake Havasu -> CA-NV).',$amber) )
$x=30
foreach($c in $cards){
  Box $g $x 80 300 300 $lt $bd 1.5; Box $g $x 80 300 44 $c[2] $null
  T $g $c[0] (Fnt 14 'Bold') $white ($x+16) 92
  # word-wrap body
  $words=$c[1].Split(' '); $line=''; $yy=140
  foreach($w in $words){ $t=if($line){"$line $w"}else{$w}; if($t.Length -gt 34){ T $g $line (Fnt 11) $ink ($x+16) $yy; $yy+=24; $line=$w } else { $line=$t } }
  if($line){ T $g $line (Fnt 11) $ink ($x+16) $yy }
  $x+=320
}
T $g 'Tip: after changing any of these, click Solve Model again - the cost only updates when you re-solve.' (Fnt 11 'Bold') $ink 30 398
Save $a 'land_web.png'
Set-Content 'C:\Users\johnsong\AppData\Local\KiroBuild\landing_images.txt' 'IMAGES DONE'
