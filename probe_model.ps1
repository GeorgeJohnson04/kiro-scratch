param([string[]]$Files)
# Read-only probe: Solver model names, block sizes and the first formula of each constraint block.
$ErrorActionPreference = 'Stop'
$root = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models'
$out = Join-Path $PSScriptRoot 'probe_model.txt'
"" | Set-Content $out
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
$xl.AutomationSecurity = 3   # force-disable macros while probing
try {
    if (-not $Files) {
        $Files = Get-ChildItem -LiteralPath $root -Recurse -Filter *.xlsm | Where-Object { $_.Name -ne 'MixedFormulator7.8.xlsm' } | Sort-Object FullName | ForEach-Object { $_.FullName.Substring($root.Length + 1) }
    }
    foreach ($rel in $Files) {
        $p = Join-Path $root $rel
        $t0 = Get-Date
        $wb = $xl.Workbooks.Open($p, 0, $true)
        $ws = $wb.Worksheets.Item('ModelBase')
        $line = "== $rel  calc=" + $xl.Calculation
        Add-Content $out $line
        $names = @{}
        foreach ($n in $ws.Names) {
            $nm = $n.Name -replace '^.*!', ''
            if ($nm -like 'solver_*') { $names[$nm] = $n.RefersTo }
        }
        $num = [int]($names['solver_num'] -replace '[^0-9]', '')
        Add-Content $out ("  adj=" + $names['solver_adj'] + " opt=" + $names['solver_opt'] + " typ=" + $names['solver_typ'] + " neg=" + $names['solver_neg'] + " num=" + $num)
        for ($k = 1; $k -le $num; $k++) {
            $lhs = $names["solver_lhs$k"]; $rel2 = $names["solver_rel$k"]; $rhs = $names["solver_rhs$k"]
            $f = ''
            try { $r = $ws.Range(($lhs -replace '^=', '' -replace '^.*!', '')); $f = $r.Cells.Item(1, 1).Formula } catch { $f = '?' }
            $fr = ''
            try { $r2 = $ws.Range(($rhs -replace '^=', '' -replace '^.*!', '')); $fr = $r2.Cells.Item(1, 1).Formula } catch { $fr = '(const)' }
            Add-Content $out ("  c{0}: {1} rel{2} {3} | lhs1: {4} | rhs1: {5}" -f $k, $lhs, $rel2, $rhs, $f, $fr)
        }
        $adj = ($names['solver_adj'] -replace '^=', '') -split ','
        $i = 0
        foreach ($a in $adj) {
            $r = $ws.Range(($a -replace '^.*!', ''))
            $lab = $ws.Cells.Item($r.Row - 2, $r.Column).Text + ' / ' + $ws.Cells.Item($r.Row - 1, $r.Column).Text + ' / ' + $ws.Cells.Item($r.Row - 1, $r.Column - 1).Text
            Add-Content $out ("  adj{0}: {1} rows={2} cols={3} first={4} | captions: {5}" -f $i, $a, $r.Rows.Count, $r.Columns.Count, $r.Cells.Item(1, 1).Formula, $lab)
            $i++
        }
        # objective pieces
        Add-Content $out ("  D3=" + $ws.Range('D3').Formula + "  D4=" + $ws.Range('D4').Formula + " value=" + $ws.Range('D4').Value2)
        foreach ($nm in @('Period1_p_Contract', 'Period1_p_Price', 'Period1_p_Trans_Cost', 'Period1_p_Perc', 'Period1_p_Ship')) {
            try { $rr = $wb.Names.Item($nm).RefersTo } catch { $rr = 'missing' }
            Add-Content $out ("  $nm = $rr")
        }
        $wb.Close($false)
        Add-Content $out ("  ({0:N1}s)" -f ((Get-Date) - $t0).TotalSeconds)
    }
} catch {
    Add-Content $out ("ERROR: " + $_.Exception.Message + " at " + $_.InvocationInfo.ScriptLineNumber)
} finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Add-Content $out "done"
}
