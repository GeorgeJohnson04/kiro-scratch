param(
  [string]$root = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output',
  [string]$work = 'C:\Users\johnsong\AppData\Local\KiroBuild\btn',
  [string]$bas  = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output\KiroSolver.bas',
  [string]$log  = 'C:\Users\johnsong\AppData\Local\KiroBuild\apply_button.txt',
  [int]$only = 0,
  [switch]$CopyBack
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add([string]$s); [System.IO.File]::WriteAllLines($log,$o) }
function D($v){ if($v -is [array]){ $v=$v[0] }; try{ return [math]::Round([double]$v,1) }catch{ return 0 } }
New-Item -ItemType Directory -Force -Path $work | Out-Null
$files = Get-ChildItem $root -Recurse -Filter '*.xlsm' | Sort-Object FullName
if($only -gt 0){ $files = $files | Select-Object -First $only }
L('RUNID ' + (Get-Date -Format 'HH:mm:ss') + '   files=' + $files.Count + '   CopyBack=' + [bool]$CopyBack)

$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}

$okCount=0; $errCount=0
foreach($f in $files){
  $wb=$null
  $name=$f.Name
  $localCopy = Join-Path $work $name
  try{
    L('----------------------------------------------------------------')
    L('FILE: ' + $name)
    Copy-Item $f.FullName $localCopy -Force
    $wb=$xl.Workbooks.Open($localCopy,0,$false)
    $mb=$null; try{ $mb=$wb.Worksheets.Item('ModelBase') }catch{}
    if($null -eq $mb){ L('  !! no ModelBase - skipped'); $wb.Close($false); $errCount++; continue }

    # locate New Base button (match by onAction/text), else first button
    $nb=$null
    foreach($b in @($mb.Buttons())){ $oa=[string]$b.OnAction; $tx=[string]$b.Text; if($oa -match 'NewBase' -or $tx -match 'New Base'){ $nb=$b; break } }
    if($null -eq $nb){ foreach($b in @($mb.Buttons())){ $nb=$b; break } }
    if($nb){ $bl=[double]$nb.Left; $bt=[double]$nb.Top; $bw=[double]$nb.Width; $bh=[double]$nb.Height; L('  NewBase: left='+(D $bl)+' top='+(D $bt)+' w='+(D $bw)+' h='+(D $bh)+' text="'+[string]$nb.Text+'"') }
    else { $bl=5; $bt=18; $bw=106; $bh=23; L('  (no existing button; using default anchor)') }

    # column C left boundary (A width + B width) -> confirm button stays in A:B margin
    $cA=[double](D $mb.Columns(1).Width); $cB=[double](D $mb.Columns(2).Width); $cLeft=$cA+$cB
    L('  colA.W='+$cA+' colB.W='+$cB+' -> column C starts at left='+$cLeft)

    # place Solve Model directly below New Base, same left; cap width to stay strictly inside A:B margin
    $sl=$bl; $sh2=$bh; $st=$bt+$bh+4
    $maxW = $cLeft - $sl - 1.0
    $sw = [math]::Min($bw, $maxW)
    if($sw -lt 40){ $sw = $bw }   # safety fallback if margin is unexpectedly tiny

    # remove any prior Solve button (idempotent)
    foreach($b in @($mb.Buttons())){ try{ if([string]$b.Name -eq 'btnSolveModel' -or [string]$b.Text -like 'Solve*'){ $b.Delete() } }catch{} }

    $btn=$mb.Buttons().Add($sl,$st,$sw,$sh2)
    $btn.Text='Solve Model'
    $btn.OnAction='SolveModel'
    $btn.Name='btnSolveModel'
    L('  Solve Model button placed: left='+(D $sl)+' top='+(D $st)+' w='+(D $sw)+' h='+(D $sh2)+'  (right edge='+(D ($sl+$sw))+')')
    $inMargin = (($sl+$sw) -le $cLeft)
    L('  stays strictly within A:B margin (no column-C overlap): ' + $inMargin)

    # data-coverage probe: list non-empty cells in A1:C12
    $vv=$mb.Range('A1:C12').Value2
    $hits=@()
    if($vv){ for($r=1;$r -le 12;$r++){ for($c=1;$c -le 3;$c++){ $x=$vv[$r,$c]; if($null -ne $x -and ([string]$x).Trim() -ne ''){ $colL=[char](64+$c); $hits+=($colL+$r+'="'+([string]$x)+'"') } } } }
    L('  non-empty cells A1:C12: ' + (($hits) -join '  '))

    # SAFETY: assert the button footprint (cols A:B, rows 4-5) has no data
    $coverWarn=$false; $cover=@()
    if($vv){ foreach($rc in @(@(4,1),@(4,2),@(5,1),@(5,2))){ $x=$vv[$rc[0],$rc[1]]; if($null -ne $x -and ([string]$x).Trim() -ne ''){ $cover+=([char](64+$rc[1])+$rc[0]) } } }
    if($cover.Count -gt 0){ $coverWarn=$true; L('  *** WARNING: data under button footprint at ' + ($cover -join ',') + ' - will NOT copy back ***') }

    # ensure KiroSolver present (refresh to shipped version)
    foreach($c in $wb.VBProject.VBComponents){ if($c.Name -eq 'KiroSolver'){ $wb.VBProject.VBComponents.Remove($c); break } }
    $wb.VBProject.VBComponents.Import($bas) | Out-Null
    L('  KiroSolver imported')

    $wb.Save()
    $wb.Close($false); $wb=$null
    if($CopyBack){
      if($coverWarn){ L('  COPY BACK SKIPPED (coverage warning)') }
      else { Copy-Item $localCopy $f.FullName -Force; L('  COPIED BACK to output folder') }
    }
    L('  OK')
    $okCount++
  }
  catch{
    $errCount++
    L('  ERR: ' + ($_ | Out-String))
    if($wb){ try{$wb.Close($false)}catch{} }
    # recreate Excel in case it is wedged
    try{$xl.Quit()}catch{}
    try{[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null}catch{}
    Start-Sleep -Milliseconds 400
    $xl=New-Object -ComObject Excel.Application
    $xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
    try{$xl.AutomationSecurity=1}catch{}
  }
}
try{$xl.Quit()}catch{}; try{[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null}catch{}
L('DONE  ok=' + $okCount + ' err=' + $errCount)
