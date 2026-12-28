Add-Type -AssemblyName System.IO.Compression.FileSystem
$root = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\Histrocial Models'
$out = Join-Path $PSScriptRoot 'zipinfo.txt'
"" | Set-Content $out
Get-ChildItem -LiteralPath $root -Recurse -Include *.xlsm, *.xlsx | Sort-Object FullName | ForEach-Object {
    $f = $_
    try {
        $z = [System.IO.Compression.ZipFile]::OpenRead($f.FullName)
        $names = $z.Entries | ForEach-Object { $_.FullName }
        $vba = $z.Entries | Where-Object { $_.FullName -eq 'xl/vbaProject.bin' }
        $vml = ($names | Where-Object { $_ -like 'xl/drawings/vmlDrawing*' }).Count
        $draw = ($names | Where-Object { $_ -like 'xl/drawings/drawing*.xml' }).Count
        $ctrl = ($names | Where-Object { $_ -like 'xl/ctrlProps/*' }).Count
        $cui = ($names | Where-Object { $_ -like 'customUI/*' }) -join ','
        $sheets = ($names | Where-Object { $_ -like 'xl/worksheets/sheet*.xml' }).Count
        $wbx = $z.Entries | Where-Object { $_.FullName -eq 'xl/workbook.xml' }
        $sr = New-Object System.IO.StreamReader($wbx.Open())
        $wbtext = $sr.ReadToEnd(); $sr.Close()
        $code = if ($wbtext -match 'codeName="([^"]+)"') { $Matches[1] } else { '-' }
        $calc = if ($wbtext -match '<calcPr[^>]*>') { $Matches[0] } else { '-' }
        $line = '{0} | vba={1} | sheets={2} | vml={3} drawings={4} ctrlProps={5} | customUI={6} | wbCodeName={7} | {8}' -f $f.FullName.Substring($root.Length), $(if ($vba) { $vba.Length } else { 'none' }), $sheets, $vml, $draw, $ctrl, $cui, $code, $calc
        $z.Dispose()
    } catch { $line = '{0} | ERROR {1}' -f $f.FullName.Substring($root.Length), $_.Exception.Message }
    Add-Content $out $line
}
