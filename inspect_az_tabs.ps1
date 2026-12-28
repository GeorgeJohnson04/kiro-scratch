param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\inspect_az_tabs.txt'
)
$ErrorActionPreference='Stop'
$o=New-Object System.Collections.Generic.List[string]
function L($s){ $o.Add($s); [System.IO.File]::WriteAllLines($out,$o) }
$xl=New-Object -ComObject Excel.Application
$xl.Visible=$false;$xl.DisplayAlerts=$false;$xl.AskToUpdateLinks=$false;$xl.EnableEvents=$false
try{$xl.AutomationSecurity=1}catch{}
$wb=$null
try{
  $wb=$xl.Workbooks.Open($az,0,$true)
  foreach($ws in $wb.Worksheets){
    $ur=$ws.UsedRange
    L("=== TAB: " + $ws.Name + "  (used " + $ur.Rows.Count + " rows x " + $ur.Columns.Count + " cols, visible=" + $ws.Visible + ") ===")
    # shapes: textboxes (notes) and buttons
    foreach($sh in $ws.Shapes){
      $t=''
      try{ if($sh.TextFrame2.HasText){ $t=[string]$sh.TextFrame2.TextRange.Text } }catch{}
      $oa=''
      try{ $oa=[string]$sh.OnAction }catch{}
      $t=$t -replace "\s+"," "
      if($t.Length -gt 140){ $t=$t.Substring(0,140)+"..." }
      L(("  SHAPE name='{0}' type={1} onAction='{2}' text='{3}'" -f $sh.Name,$sh.Type,$oa,$t))
    }
    try{ if($ws.Comments.Count -gt 0){ L("  CELL COMMENTS: " + $ws.Comments.Count) } }catch{}
    # on non-ModelBase tabs, sample long-text cells (likely manager notes)
    if($ws.Name -ne 'ModelBase'){
      $v=$ur.Value2
      if($v -is [object[,]]){
        $ro=$v.GetUpperBound(0); $co=$v.GetUpperBound(1); $n=0
        for($r=1;$r -le $ro -and $n -lt 20;$r++){ for($c=1;$c -le $co -and $n -lt 20;$c++){
          $x=$v[$r,$c]
          if($x -is [string] -and $x.Trim().Length -gt 45){
            $addr=$ur.Cells($r,$c).Address($false,$false)
            $s=($x -replace "\s+"," "); if($s.Length -gt 120){$s=$s.Substring(0,120)+"..."}
            L(("    TEXT {0}: {1}" -f $addr,$s)); $n++
          }
        }}
      }
    }
  }
  $wb.Close($false)
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
