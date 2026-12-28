param(
  [string]$az = 'C:\Users\johnsong\AppData\Local\KiroBuild\webapp_pilot\AZ 26-27 Working.xlsm',
  [string]$out = 'C:\Users\johnsong\AppData\Local\KiroBuild\inspect2_az.txt'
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
    $sc=0; try{ $sc=$ws.Shapes.Count }catch{}
    $cc=0; try{ $cc=$ws.Comments.Count }catch{}
    L(("=== {0}  | used {1}x{2} | shapes={3} | comments={4} ===" -f $ws.Name,$ur.Rows.Count,$ur.Columns.Count,$sc,$cc))
    if($ws.Name -ne 'ModelBase'){
      $v=$ur.Value2
      if($v -is [object[,]]){
        $ro=$v.GetUpperBound(0); $co=$v.GetUpperBound(1); $n=0
        for($r=1;$r -le $ro -and $n -lt 25;$r++){ for($c=1;$c -le $co -and $n -lt 25;$c++){
          $x=$v[$r,$c]
          if($x -is [string] -and $x.Trim().Length -gt 45){
            $addr=$ur.Cells($r,$c).Address($false,$false)
            $s=($x -replace "\s+"," "); if($s.Length -gt 110){$s=$s.Substring(0,110)+"..."}
            L(("    note-cell {0}: {1}" -f $addr,$s)); $n++
          }
        }}
      }
    }
  }
  $wb.Close($false)
}
catch{ L("ERR: " + ($_ | Out-String)) }
finally{ if($wb){try{$wb.Close($false)}catch{}}; try{$xl.Quit()}catch{}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
