param(
  [string]$LocalOut = 'C:\Users\johnsong\AppData\Local\KiroBuild\out',
  [string]$OutRoot  = 'c:\Users\johnsong\OneDrive - AmeriGas Propane\Desktop\Kiro Projects\Model\New Excel Version\New Model Kiro output'
)
$ErrorActionPreference='Stop'
$n = 0
Get-ChildItem -Path $LocalOut -Recurse -Filter *.xlsm | ForEach-Object {
  $region = Split-Path (Split-Path $_.FullName -Parent) -Leaf
  $dstDir = Join-Path $OutRoot $region
  New-Item -ItemType Directory -Force -Path $dstDir | Out-Null
  Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $dstDir $_.Name) -Force
  $n++
  Write-Output ("copied -> " + $region + "\" + $_.Name)
}
Write-Output ("TOTAL copied: " + $n)
