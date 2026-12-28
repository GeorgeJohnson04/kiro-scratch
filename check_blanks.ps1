$ErrorActionPreference='Stop'
$models = @(
  @('Alaska_B','C:\Users\johnsong\AppData\Local\KiroBuild\Alaska\Alaska 26-27 Baseline.xlsm'),
  @('Carolinas_B','C:\Users\johnsong\AppData\Local\KiroBuild\ref\Carolinas_B.xlsm'),
  @('NE_W','C:\Users\johnsong\AppData\Local\KiroBuild\ref\NE_W.xlsm')
)
$out = New-Object System.Collections.Generic.List[string]
function Flush(){ [System.IO.File]::WriteAllLines('C:\Users\johnsong\AppData\Local\KiroBuild\models\blanks.txt', $out) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible=$false; $xl.DisplayAlerts=$false; $xl.AskToUpdateLinks=$false; $xl.EnableEvents=$false
try { $xl.AutomationSecurity=3 } catch {}
try {
  foreach($pair in $models){
    $name=$pair[0]; $path=$pair[1]
    $wb=$xl.Workbooks.Open($path,0,$true)
    $ws=$wb.Worksheets.Item('ModelBase')
    $blank=0;$zero=0;$pos=0;$k1000=0;$text=0;$total=0
    for($p=1;$p -le 12;$p++){
      $nm=$null
      try { $nm=$ws.Names.Item("Period$p`_p_Trans_Cost").RefersTo } catch {}
      if($null -eq $nm){ try { $nm=$wb.Names.Item("Period$p`_p_Trans_Cost").RefersTo } catch {} }
      if($null -eq $nm){ continue }
      $a1=([string]$nm); $a1=$a1.Substring($a1.IndexOf('!')+1)
      $v=$ws.Range($a1).Value2
      if($v -is [System.Array]){
        $r0=$v.GetLowerBound(0);$r1=$v.GetUpperBound(0);$c0=$v.GetLowerBound(1);$c1=$v.GetUpperBound(1)
        for($r=$r0;$r -le $r1;$r++){ for($c=$c0;$c -le $c1;$c++){
          $x=$v.GetValue($r,$c); $total++
          if($null -eq $x){ $blank++ }
          elseif($x -is [string]){ if($x.Trim() -eq ''){$blank++}else{$text++} }
          elseif($x -is [double]){ if($x -eq 0){$zero++} elseif($x -ge 999.9 -and $x -le 1000.1){$k1000++} else {$pos++} }
          else { $text++ }
        }}
      }
    }
    $out.Add(("{0}: total={1} blank={2} zero={3} pos={4} ~1000={5} text={6}" -f $name,$total,$blank,$zero,$pos,$k1000,$text)); Flush
    $wb.Close($false)
  }
  Write-Host "OK"
}
catch { $out.Add("ERR: "+($_|Out-String)); Flush }
finally { try { $xl.Quit() } catch {}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)|Out-Null }
