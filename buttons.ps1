Add-Type -AssemblyName System.IO.Compression.FileSystem
$root = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models'
$out = Join-Path $PSScriptRoot 'buttons.txt'
"" | Set-Content $out
function ReadEntry($z, $name) {
    $e = $z.Entries | Where-Object { $_.FullName -eq $name }
    if (-not $e) { return $null }
    $sr = New-Object System.IO.StreamReader($e.Open())
    $t = $sr.ReadToEnd(); $sr.Close(); return $t
}
foreach ($rel in @('Rockies\MT-WY 26-27 Working.xlsm', 'Alaska\Alaska 26-27 Baseline.xlsm', 'West\CA-NV 26-27 Working.xlsm')) {
    $p = Join-Path $root $rel
    $z = [System.IO.Compression.ZipFile]::OpenRead($p)
    Add-Content $out "===== $rel"
    $wb = ReadEntry $z 'xl/workbook.xml'
    $wbrels = ReadEntry $z 'xl/_rels/workbook.xml.rels'
    # sheet name -> file
    $sheetMap = @{}
    foreach ($m in [regex]::Matches($wb, '<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"')) {
        $rid = $m.Groups[2].Value
        $t = [regex]::Match($wbrels, 'Id="' + $rid + '"[^>]*Target="([^"]+)"').Groups[1].Value
        if (-not $t) { $t = [regex]::Match($wbrels, 'Target="([^"]+)"[^>]*Id="' + $rid + '"').Groups[1].Value }
        $sheetMap[$m.Groups[1].Value] = $t
        Add-Content $out ("sheet {0} -> {1}" -f $m.Groups[1].Value, $t)
    }
    foreach ($e in $z.Entries) {
        if ($e.FullName -like 'xl/worksheets/_rels/*.rels') {
            $t = ReadEntry $z $e.FullName
            if ($t -match 'ctrlProp|vmlDrawing|drawing') {
                Add-Content $out ("rels {0}: {1}" -f $e.FullName, (([regex]::Matches($t, 'Target="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }) -join ', '))
            }
        }
        if ($e.FullName -like 'xl/ctrlProps/*') { Add-Content $out ("{0}: {1}" -f $e.FullName, (ReadEntry $z $e.FullName)) }
        if ($e.FullName -like 'xl/drawings/vmlDrawing*') {
            $t = ReadEntry $z $e.FullName
            foreach ($m in [regex]::Matches($t, '<x:ClientData ObjectType="([^"]+)"[\s\S]*?</x:ClientData>')) {
                $blk = $m.Value
                $macro = [regex]::Match($blk, '<x:FmlaMacro>([^<]*)</x:FmlaMacro>').Groups[1].Value
                $anchor = [regex]::Match($blk, '<x:Anchor>([^<]*)</x:Anchor>').Groups[1].Value
                if ($m.Groups[1].Value -ne 'Note') { Add-Content $out ("{0}: object={1} macro={2} anchor={3}" -f $e.FullName, $m.Groups[1].Value, $macro, $anchor) }
            }
            $txt = [regex]::Matches($t, '<div[^>]*>([\s\S]*?)</div>') | ForEach-Object { ($_.Groups[1].Value -replace '<[^>]+>', '').Trim() } | Where-Object { $_ }
            if ($txt) { Add-Content $out ("   text: " + (($txt | Select-Object -First 5) -join ' | ')) }
        }
    }
    # UTF-16 names inside vbaProject.bin
    $e = $z.Entries | Where-Object { $_.FullName -eq 'xl/vbaProject.bin' }
    $ms = New-Object System.IO.MemoryStream; $s = $e.Open(); $s.CopyTo($ms); $s.Close()
    $bytes = $ms.ToArray()
    $u = [System.Text.Encoding]::Unicode.GetString($bytes)
    $names = [regex]::Matches($u, '[A-Za-z_][A-Za-z0-9_]{2,40}') | ForEach-Object { $_.Value } | Sort-Object -Unique
    Add-Content $out ("vba utf16 names: " + ($names -join ', '))
    $a = [System.Text.Encoding]::ASCII.GetString($bytes)
    $hits = [regex]::Matches($a, '(Solver[A-Za-z]*|OpenSolver[A-Za-z]*|RunOpenSolver|Sub [A-Za-z_]+|Application\.Run)') | ForEach-Object { $_.Value } | Sort-Object -Unique
    Add-Content $out ("vba ascii hits: " + ($hits -join ', '))
    $z.Dispose()
}
