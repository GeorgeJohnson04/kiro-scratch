$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$ImgDir = 'C:\Users\johnsong\AppData\Local\KiroBuild\guide_img'
New-Item -ItemType Directory -Force -Path $ImgDir | Out-Null

function C([int]$r,[int]$g,[int]$b){ [System.Drawing.Color]::FromArgb($r,$g,$b) }
$colText  = C 33 33 33
$colSub   = C 90 90 90
$colBlue  = C 0 112 192
$colGreen = C 46 125 50
$colRed   = C 198 40 40
$colBorder= C 170 170 170
$colLt    = C 245 245 245
$white    = [System.Drawing.Color]::White

function Fnt([single]$sz,$style='Regular'){ New-Object System.Drawing.Font('Segoe UI',[single]$sz,[Enum]::Parse([System.Drawing.FontStyle],$style)) }
function Br($c){ New-Object System.Drawing.SolidBrush($c) }
function Pn($c,[single]$w){ New-Object System.Drawing.Pen($c,[single]$w) }

function NewG([int]$w,[int]$h){
  $bmp = New-Object System.Drawing.Bitmap($w,$h)
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
  $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
  $g.Clear($white)
  ,@($bmp,$g)
}
function T($g,$s,$f,$c,[single]$x,[single]$y){ $g.DrawString($s,$f,(Br $c),[single]$x,[single]$y) }
function Rect($g,[single]$x,[single]$y,[single]$w,[single]$h,$fill,$border,[single]$bw=1.5){
  if($fill){ $g.FillRectangle((Br $fill),$x,$y,$w,$h) }
  if($border){ $g.DrawRectangle((Pn $border $bw),$x,$y,$w,$h) }
}
function Save($arr,$name){ $arr[1].Dispose(); $arr[0].Save((Join-Path $ImgDir $name),[System.Drawing.Imaging.ImageFormat]::Png); $arr[0].Dispose() }

# ---------- IMAGE 1 : Before vs Now ----------
$a = NewG 1000 430; $g=$a[1]
T $g 'How the models run: before vs. now' (Fnt 19 'Bold') $colText 30 18
# left panel (before)
Rect $g 30 70 450 330 $colLt $colBorder
Rect $g 30 70 450 46 (C 244 199 195) $colRed 1
T $g 'BEFORE  -  OpenSolver add-in' (Fnt 14 'Bold') $colRed 48 80
$by=132
foreach($line in @(
  'Needed the OpenSolver add-in + CBC engine installed',
  'Launched from the OpenSolver menu / ribbon',
  'Minutes to hours per model',
  'Excel and the PC would bog down / freeze',
  'Depended on an external, third-party tool')){
  $g.FillEllipse((Br $colRed),48,($by+6),8,8); T $g $line (Fnt 12) $colText 66 $by; $by+=50
}
# right panel (now)
Rect $g 520 70 450 330 $colLt $colBorder
Rect $g 520 70 450 46 (C 200 230 201) $colGreen 1
T $g 'NOW  -  built-in solver' (Fnt 14 'Bold') $colGreen 538 80
$by=132
foreach($line in @(
  'One small macro already inside the workbook',
  'Press  Ctrl + Shift + K  (no menus to hunt for)',
  'Seconds for almost every model',
  'No add-ins, no internet, no system slow-down',
  'Same inputs, same layout, same results')){
  $g.FillEllipse((Br $colGreen),538,($by+6),8,8); T $g $line (Fnt 12) $colText 556 $by; $by+=50
}
# arrow
$arrow = New-Object System.Drawing.Drawing2D.AdjustableArrowCap(5,5)
$pa = Pn $colBlue 4; $pa.CustomEndCap = $arrow
$g.DrawLine($pa,485,235,515,235)
Save $a 'img1_before_after.png'

# ---------- IMAGE 2 : How to run ----------
$a = NewG 1000 470; $g=$a[1]
T $g 'Running a model (3 steps)' (Fnt 19 'Bold') $colText 30 18
$steps=@('1.  Open the file and click  Enable Content  (yellow bar), if prompted.',
         '2.  Press  Ctrl + Shift + K.   (Or: Alt + F8, pick SolveModel, click Run.)',
         '3.  Read the pop-up with the result.')
$y=64; foreach($s in $steps){ T $g $s (Fnt 13) $colText 32 $y; $y+=34 }
# mock Macro dialog
$dx=60; $dy=185; $dw=520; $dh=250
Rect $g $dx $dy $dw $dh $white $colBorder 1.5
Rect $g $dx $dy $dw 34 $colBlue $null
T $g 'Macro' (Fnt 12 'Bold') $white ($dx+12) ($dy+7)
T $g 'Macro name:' (Fnt 11) $colText ($dx+16) ($dy+46)
# list box
$lx=$dx+16; $ly=$dy+72; $lw=330; $lh=150
Rect $g $lx $ly $lw $lh $white $colBorder 1
$rows=@('Auto_Open','KiroSolveRibbon','SolveModel','ThisWorkbook.NewBase')
$ry=$ly+6
foreach($r in $rows){
  if($r -eq 'SolveModel'){ Rect $g ($lx+2) ($ry-2) ($lw-4) 30 $colBlue $null; T $g $r (Fnt 12 'Bold') $white ($lx+10) $ry }
  else { T $g $r (Fnt 12) $colText ($lx+10) $ry }
  $ry+=34
}
# buttons
$bx=$dx+360
foreach($b in @(@('Run',$true),@('Cancel',$false),@('Step Into',$false),@('Edit',$false))){
  $fill = if($b[1]){ C 222 235 247 } else { $colLt }
  Rect $g $bx ($dy+72+($rows.IndexOf('x'))) 0 0 $null $null
}
$bb=$dy+72
foreach($b in @('Run','Cancel','Edit','Delete')){
  $fill = if($b -eq 'Run'){ C 222 235 247 } else { $colLt }
  Rect $g $bx $bb 120 32 $fill $colBorder 1
  $tb = if($b -eq 'Run'){ 'Bold' } else { 'Regular' }
  T $g $b (Fnt 11 $tb) $colText ($bx+42) ($bb+6); $bb+=40
}
# callout for shortcut
Rect $g 640 210 320 120 (C 255 249 196) (C 251 192 45) 1.5
T $g 'Fastest way' (Fnt 12 'Bold') (C 120 90 0) 660 224
T $g 'Just press' (Fnt 12) $colText 660 254
T $g 'Ctrl + Shift + K' (Fnt 16 'Bold') $colBlue 660 280
Save $a 'img2_how_to_run.png'

# ---------- IMAGE 3 : Result pop-ups ----------
$a = NewG 1000 420; $g=$a[1]
T $g 'What you will see' (Fnt 19 'Bold') $colText 30 18
# optimal box
$dx=50; $dy=70; $dw=620; $dh=140
Rect $g $dx $dy $dw $dh $white $colBorder 1.5
Rect $g $dx $dy $dw 32 $colBlue $null
T $g 'Kiro Solver' (Fnt 11 'Bold') $white ($dx+12) ($dy+6)
$g.FillEllipse((Br $colBlue),($dx+22),($dy+58),40,40); T $g 'i' (Fnt 20 'Bold') $white ($dx+38) ($dy+62)
T $g 'KIRO OPTIMAL.  Cost = 3,275,136.24' (Fnt 13 'Bold') $colText ($dx+85) ($dy+56)
T $g '0.3 s   |   verified OK' (Fnt 12) $colSub ($dx+85) ($dy+84)
Rect $g ($dx+$dw-110) ($dy+$dh-44) 90 30 (C 222 235 247) $colBorder 1; T $g 'OK' (Fnt 11 'Bold') $colText ($dx+$dw-75) ($dy+$dh-38)
T $g 'Solved - the plan is filled in and cell D4 shows the cost.' (Fnt 11) $colGreen ($dx) ($dy+$dh+10)
# infeasible box
$dx=50; $dy=270; $dw=900; $dh=120
Rect $g $dx $dy $dw $dh $white $colBorder 1.5
Rect $g $dx $dy $dw 32 $colBlue $null
T $g 'Kiro Solver' (Fnt 11 'Bold') $white ($dx+12) ($dy+6)
$g.FillEllipse((Br (C 255 193 7)),($dx+22),($dy+50),40,40); T $g '!' (Fnt 20 'Bold') $white ($dx+38) ($dy+54)
T $g 'KIRO: INFEASIBLE. Short by 1,927 kgal. Demand unmet 1,927 kgal' (Fnt 12 'Bold') $colText ($dx+85) ($dy+48)
T $g '(not enough supply). Your original values are restored - nothing written.' (Fnt 11) $colSub ($dx+85) ($dy+74)
Save $a 'img3_results.png'

# ---------- IMAGE 4 : One-time setup (VBE import) ----------
$a = NewG 1000 430; $g=$a[1]
T $g 'One-time setup per workbook (IT / power user)' (Fnt 18 'Bold') $colText 30 18
$steps=@('1.  Press  Alt + F11  to open the VBA editor.',
         '2.  File  ->  Import File...  ->  choose  KiroSolver.bas',
         '3.  Save the workbook (keep .xlsm) and reopen it once.')
$y=60; foreach($s in $steps){ T $g $s (Fnt 13) $colText 32 $y; $y+=32 }
# mock VBE window
$dx=60; $dy=170; $dw=430; $dh=230
Rect $g $dx $dy $dw $dh $white $colBorder 1.5
Rect $g $dx $dy $dw 30 (C 60 60 60) $null
T $g 'Microsoft Visual Basic for Applications' (Fnt 10 'Bold') $white ($dx+10) ($dy+6)
T $g 'Project - VBAProject' (Fnt 10 'Bold') $colText ($dx+12) ($dy+40)
$tree=@(@('VBAProject (YourModel.xlsm)',0),@('Microsoft Excel Objects',1),@('ThisWorkbook',2),@('Modules',1),@('KiroSolver',2))
$ty=$dy+68
foreach($node in $tree){
  $ind=$dx+20+($node[1]*22)
  if($node[0] -eq 'KiroSolver'){ Rect $g ($ind-2) ($ty-2) 180 26 $colBlue $null; T $g $node[0] (Fnt 11 'Bold') $white $ind $ty }
  else { T $g $node[0] (Fnt 11) $colText $ind $ty }
  $ty+=30
}
# callout
Rect $g 540 180 400 150 (C 255 249 196) (C 251 192 45) 1.5
T $g 'You only do this once per file.' (Fnt 12 'Bold') (C 120 90 0) 560 196
T $g 'After importing, the KiroSolver' (Fnt 12) $colText 560 228
T $g 'module appears under Modules.' (Fnt 12) $colText 560 252
T $g 'Then Ctrl+Shift+K works forever.' (Fnt 12) $colText 560 286
Save $a 'img4_setup.png'

# ---------- IMAGE 5 : New Base unchanged ----------
$a = NewG 1000 300; $g=$a[1]
T $g 'The New Base button is unchanged' (Fnt 18 'Bold') $colText 30 18
# worksheet fragment
$dx=50; $dy=70; $dw=500; $dh=180
Rect $g $dx $dy $dw $dh $white $colBorder 1
for($i=1;$i -le 5;$i++){ $g.DrawLine((Pn (C 225 225 225) 1),$dx,($dy+$i*30),($dx+$dw),($dy+$i*30)) }
for($i=1;$i -le 7;$i++){ $g.DrawLine((Pn (C 225 225 225) 1),($dx+$i*62),$dy,($dx+$i*62),($dy+$dh)) }
Rect $g ($dx+40) ($dy+60) 140 44 (C 225 225 225) (C 120 120 120) 1.5
T $g 'New Base' (Fnt 13 'Bold') $colText ($dx+66) ($dy+72)
# note
Rect $g 600 90 360 140 $colLt $colBorder 1
T $g 'Works exactly as before.' (Fnt 12 'Bold') $colGreen 618 104
T $g '1) Solve with Ctrl+Shift+K' (Fnt 12) $colText 618 136
T $g '2) Review the plan' (Fnt 12) $colText 618 164
T $g '3) Click New Base to lock it in' (Fnt 12) $colText 618 192
Save $a 'img5_newbase.png'

Write-Output "IMAGES DONE"

# =================  BUILD THE WORD DOCUMENT  =================
$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
  $doc = $word.Documents.Add()
  $sel = $word.Selection
  function Para($text,$style){ $sel.Style = $doc.Styles.Item($style); $sel.TypeText($text); $sel.TypeParagraph() }
  function Body($text){ $sel.Style = $doc.Styles.Item('Normal'); $sel.TypeText($text); $sel.TypeParagraph() }
  function Bullet($text){ $sel.Style = $doc.Styles.Item('List Bullet'); $sel.TypeText($text); $sel.TypeParagraph() }
  function Pic($file){
    $sel.Style = $doc.Styles.Item('Normal')
    $sel.ParagraphFormat.Alignment = 1
    $ls = $sel.InlineShapes.AddPicture((Join-Path $ImgDir $file))
    $ls.LockAspectRatio = -1
    if($ls.Width -gt 460){ $ls.Width = 460 }
    $sel.TypeParagraph()
    $sel.ParagraphFormat.Alignment = 0
  }
  function Caption($text){ $sel.ParagraphFormat.Alignment = 1; $sel.Font.Italic = 1; $sel.Font.Size = 9; $sel.TypeText($text); $sel.TypeParagraph(); $sel.Font.Italic = 0; $sel.Font.Size = 11; $sel.ParagraphFormat.Alignment = 0 }

  Para 'Supply Planning Models: What Changed' 'Title'
  Body 'Prepared for managers - summary of the change from OpenSolver to the built-in Excel solver (KiroSolver).'
  $sel.TypeParagraph()

  Para 'The short version' 'Heading 1'
  Body 'The 23 area supply-planning models used to be solved with OpenSolver, a third-party add-in that drove an external engine (CBC). That approach was slow - minutes to hours per model - and it bogged down Excel and the PC.'
  Body 'The models now solve with a small built-in macro that runs entirely inside Excel. There is nothing to install and no internet connection needed. The inputs, the layout, and the results are the same; only the engine and the way you start it have changed. Almost every model now finishes in a few seconds; the single largest finishes in about a minute.'
  $sel.TypeParagraph()
  Pic 'img1_before_after.png'
  Caption 'Figure 1. The old OpenSolver workflow (left) versus the new built-in solver (right).'

  Para 'What changed' 'Heading 1'
  Bullet 'Engine: OpenSolver + CBC add-in  ->  a built-in VBA solver (KiroSolver) inside the workbook.'
  Bullet 'Speed: minutes to hours  ->  seconds for most models (about a minute for the largest).'
  Bullet 'How you start it: the OpenSolver menu  ->  press Ctrl + Shift + K (or Alt + F8, choose SolveModel).'
  Bullet 'Dependencies: external add-in + engine  ->  none. No installs, no internet.'
  Bullet 'Stability: the PC no longer slows down or freezes while solving.'

  Para 'What stayed the same' 'Heading 1'
  Bullet 'Every input cell, tab, and the overall layout are unchanged.'
  Bullet 'The results match OpenSolver. Where a model was not edited since its last OpenSolver run, the cost matches to the penny.'
  Bullet 'The New Base button works exactly as before.'
  Bullet 'The output cells (lift %, shipments, storage, and the cost in D4) are written the same way.'

  Para 'How to run a model' 'Heading 1'
  Body 'Three steps:'
  Bullet 'Open the workbook and click Enable Content (the yellow bar) if it appears.'
  Bullet 'Press Ctrl + Shift + K. (Or press Alt + F8, select SolveModel, and click Run.)'
  Bullet 'Read the pop-up that reports the result.'
  Pic 'img2_how_to_run.png'
  Caption 'Figure 2. Starting the solver - the keyboard shortcut, or the Alt+F8 macro list.'

  Para 'What you will see' 'Heading 1'
  Body 'When it solves, you get a green-light message with the total cost and a "verified OK" note, and the plan is filled into the sheet. "Verified OK" means the solution was checked against the workbook''s own formulas before anything was written.'
  Body 'If a model cannot be met with the current inputs, you get an INFEASIBLE message that explains the gap (for example, demand exceeds available supply). In that case nothing is changed - your original values are left in place.'
  Pic 'img3_results.png'
  Caption 'Figure 3. A solved result (top) and an infeasible result (bottom).'

  Para 'Reading an INFEASIBLE message' 'Heading 1'
  Body 'An INFEASIBLE result is information, not an error - it means no valid plan exists for the numbers currently entered. The message states the size of the gap and the likely cause:'
  Bullet 'Not enough supply - demand is larger than the contracts (percent max) plus starting inventory can deliver.'
  Bullet 'Forced minimum lifts exceed demand, with no storage to absorb them - lower the percent minimums or open storage.'
  Bullet 'Contradictory min/max - an input has a minimum above its maximum, so no value can satisfy both. Fix the input cells.'
  Body 'These are real conditions in the data; OpenSolver would report the same.'

  Para 'One-time setup per workbook' 'Heading 1'
  Body 'This is only needed once per file, and is typically done by IT or a power user. Each model file gets the KiroSolver module imported into it.'
  Bullet 'Press Alt + F11 to open the VBA editor.'
  Bullet 'File  ->  Import File...  ->  choose KiroSolver.bas.'
  Bullet 'Save the workbook (keep the .xlsm format) and reopen it once so the Ctrl+Shift+K shortcut registers.'
  Pic 'img4_setup.png'
  Caption 'Figure 4. Importing the KiroSolver module (one time per workbook).'

  Para 'The New Base button' 'Heading 1'
  Body 'Nothing about New Base has changed. Solve the model first (Ctrl+Shift+K), review the plan, then click New Base to lock the current plan in as the baseline - exactly the same order you used with OpenSolver.'
  Pic 'img5_newbase.png'
  Caption 'Figure 5. The New Base button is unchanged.'

  Para 'Good to know' 'Heading 1'
  Bullet 'Results that differ from the old saved number usually mean the inputs were edited since the last OpenSolver run; the solver re-solves the current data.'
  Bullet 'A blank freight/transport cell now means a closed lane (never used); any number, including 0, means the lane is usable. Clear a cell to forbid a lane.'
  Bullet 'Adding supply points, demand points, or periods will not break the solver - it reads the model size each time it runs.'

  $local = 'C:\Users\johnsong\AppData\Local\KiroBuild\KiroSolver_Guide.docx'
  $doc.SaveAs2($local, 16)
  $doc.Close()
  Write-Output ("DOC SAVED: " + $local)
}
finally {
  try { $word.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
