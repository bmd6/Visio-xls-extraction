<# 
.SYNOPSIS
  Extracts embedded Excel workbooks from a Visio .vsdx by reading the ZIP container.

.DESCRIPTION
  Copies /embeddings/*.xlsx|xls|xlsb from the .vsdx to an output directory.
  Fast and robust for modern files, but does not map which page a given embedding came from.

.PARAMETER VisioPath
  Path to a .vsdx file.

.PARAMETER OutDir
  Output directory; will be created if needed.

.EXAMPLE
  .\Extract-VsdxExcelEmbeddings.ps1 -VisioPath C:\design.vsdx -OutDir C:\out
#>
param(
  [Parameter(Mandatory=$true)][string]$VisioPath,
  [Parameter(Mandatory=$true)][string]$OutDir
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (!(Test-Path $VisioPath)) { throw "File not found: $VisioPath" }
if ([IO.Path]::GetExtension($VisioPath) -ne '.vsdx') { throw "This fast path only supports .vsdx" }
if (!(Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }

Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($VisioPath)
try {
  $count = 0
  foreach ($entry in $zip.Entries) {
    if ($entry.FullName -like 'embeddings/*' -and $entry.Name -match '\.(xlsx|xls|xlsb)$') {
      $outPath = Join-Path $OutDir $entry.Name
      # de-dup filenames
      $base = [IO.Path]::GetFileNameWithoutExtension($entry.Name)
      $ext  = [IO.Path]::GetExtension($entry.Name)
      $i = 1
      while (Test-Path $outPath) {
        $outPath = Join-Path $OutDir ("{0}-{1}{2}" -f $base, $i, $ext)
        $i++
      }
      [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $outPath)
      $count++
    }
  }
  if ($count -eq 0) {
    Write-Host "No direct Excel embeddings (*.xlsx|*.xls|*.xlsb) found under /embeddings."
  } else {
    Write-Host "Extracted $count workbook(s) to $OutDir"
  }
}
finally {
  $zip.Dispose()
}
