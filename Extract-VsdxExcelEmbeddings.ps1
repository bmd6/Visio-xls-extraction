<# 
.SYNOPSIS
  Extract embedded Excel objects from .vsdx files in a directory and consolidate them
  into one workbook per Visio file, with one worksheet per embedded object.

.DESCRIPTION
  - No Visio automation used. We parse the .vsdx (ZIP/OPC) structure to map which embeddings
    belong to which page (tab) by reading /visio/pages/pages.xml and its .rels files.
  - For each Visio (.vsdx): create an .xlsx output named after the Visio file.
  - For each page: for each embedded Excel object found under /embeddings/*.xlsx|xls|xlsb,
    we open the embedded workbook and copy the FIRST visible worksheet's UsedRange (values + basic formats)
    into a new sheet in the output workbook.
  - Sheet names are the Visio tab names. If multiple embeddings exist on the same tab,
    we append _1, _2, ... in page order. Tabs without Excel embeddings are skipped.
  - Produces a CSV report (per Visio) listing PageName, IndexOnPage, EmbeddingPath, OutputSheetName.

.PARAMETER InputDir
  Directory containing .vsdx files. Use -Recurse to traverse subdirectories.

.PARAMETER OutputDir
  Directory where the consolidated .xlsx files will be written.

.PARAMETER Recurse
  Recurse into subdirectories for .vsdx discovery.

.PARAMETER Overwrite
  Overwrite existing output workbooks if present.

.PARAMETER VisibleExcel
  Show Excel UI for debugging (default: $false).

.NOTES
  - Requires desktop Excel installed. No Visio required.
  - If an embedded payload is not a direct Excel file (e.g., legacy .bin OLE package),
    we log a warning and skip it (staying true to the "zip-only" approach).
  - We copy the FIRST visible sheet from the embedded workbook. You can customize this
    (copy all sheets or a named sheet) if needed.

.EXAMPLE
  .\Export-VsdxEmbeddedExcelsToSheets.ps1 -InputDir C:\drawings -OutputDir C:\export

#>

[CmdletBinding()]
param(
  [Parameter(Mandatory=$true)][string]$InputDir,
  [Parameter(Mandatory=$true)][string]$OutputDir,
  [switch]$Recurse,
  [switch]$Overwrite,
  [switch]$VisibleExcel
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function New-SafeName {
  param([string]$Name, [int]$MaxLen = 31)
  # Excel sheet-name rules: max 31 chars, no : \ / ? * [ ]
  $n = ($Name -replace '[:\\/\?\*\[\]]','_').Trim()
  if ($n.Length -gt $MaxLen) { $n = $n.Substring(0, $MaxLen) }
  if ([string]::IsNullOrWhiteSpace($n)) { $n = 'Sheet' }
  return $n
}

function Release-ComObject([object]$com) {
  if ($null -ne $com -and [System.Runtime.InteropServices.Marshal]::IsComObject($com)) {
    [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($com)
  }
}

# Ensure output directory
if (!(Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }

# Load Zip support
Add-Type -AssemblyName System.IO.Compression.FileSystem

# Gather .vsdx files
$searchOpt = if ($Recurse) { '-Recurse' } else { $null }
$vsdxFiles = Get-ChildItem -Path $InputDir -Filter *.vsdx -File @($searchOpt) | Sort-Object FullName
if ($vsdxFiles.Count -eq 0) {
  Write-Host "No .vsdx files found under '$InputDir'." -ForegroundColor Yellow
  return
}

# Excel app (one per run for speed)
$excel = $null
try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = [bool]$VisibleExcel
  $excel.DisplayAlerts = $false

  foreach ($vsdx in $vsdxFiles) {
    Write-Host "Processing: $($vsdx.FullName)"

    $zip = [IO.Compression.ZipFile]::OpenRead($vsdx.FullName)
    try {
      # Build map: rId => page file (pageN.xml)
      #           page file => page name
      # Files we need:
      #   /visio/pages/pages.xml (list of pages and their rIds)
      #   /visio/pages/_rels/pages.xml.rels (map rId -> target pageN.xml)
      #   /visio/pages/_rels/pageN.xml.rels (list of embeddings per page)
      #   /embeddings/*.xlsx|xls|xlsb       (the payloads)
      $pagesXmlEntry = $zip.Entries | Where-Object { $_.FullName -ieq 'visio/pages/pages.xml' }
      $pagesRelsEntry = $zip.Entries | Where-Object { $_.FullName -ieq 'visio/pages/_rels/pages.xml.rels' }

      if (-not $pagesXmlEntry -or -not $pagesRelsEntry) {
        Write-Warning "Missing pages.xml or its .rels; cannot map page names. Falling back to page file names."
      }

      $relMap = @{}  # rId -> 'visio/pages/pageN.xml'
      if ($pagesRelsEntry) {
        $sr = New-Object IO.StreamReader($pagesRelsEntry.Open())
        try {
          [xml]$relsXml = $sr.ReadToEnd()
        } finally { $sr.Dispose() }
        foreach ($r in $relsXml.Relationships.Relationship) {
          # target paths in this rel are relative to /visio/pages/
          $t = [string]$r.Target
          if ($t -notmatch '^page\d+\.xml$') { continue }
          $relMap[$r.Id] = "visio/pages/$t"
        }
      }

      # Page name map: 'visio/pages/pageN.xml' -> PageName
      $pageNameMap = @{}
      if ($pagesXmlEntry) {
        $sp = New-Object IO.StreamReader($pagesXmlEntry.Open())
        try {
          [xml]$pagesXml = $sp.ReadToEnd()
        } finally { $sp.Dispose() }

        # The schema has varied slightly over Visio versions; try common patterns:
        # Typically /Pages/Page with @NameU and @Rel attributes
        $pages = @()
        if ($pagesXml.Pages.Page) { $pages = @($pagesXml.Pages.Page) }
        elseif ($pagesXml.Document.Pages.Page) { $pages = @($pagesXml.Document.Pages.Page) }

        foreach ($p in $pages) {
          $rid  = [string]$p.Rel
          $name = [string]($p.NameU ?? $p.Name ?? "Page")
          if ($relMap.ContainsKey($rid)) {
            $pageFile = $relMap[$rid]
            $pageNameMap[$pageFile] = $name
          }
        }
      }

      # Per page, find embeddings (*.xlsx|xls|xlsb) via that page's .rels
      $pageToEmbeds = [ordered]@{} # key: page file; value: list of embedding entries
      $pageRelEntries = $zip.Entries | Where-Object {
        $_.FullName -like 'visio/pages/_rels/page*.xml.rels'
      } | Sort-Object FullName

      foreach ($prel in $pageRelEntries) {
        $content = $null
        $sr2 = New-Object IO.StreamReader($prel.Open())
        try { $content = $sr2.ReadToEnd() } finally { $sr2.Dispose() }
        if (-not $content) { continue }
        [xml]$px = $content

        # Derive page file from this rels file name (visio/pages/_rels/pageN.xml.rels -> visio/pages/pageN.xml)
        $pageFile = ($prel.FullName -replace '^visio/pages/_rels/','visio/pages/') -replace '\.rels$',''
        $embeds = @()

        foreach ($r in $px.Relationships.Relationship) {
          $target = [string]$r.Target
          # Targets are relative to /visio/pages/
          # We want ../embeddings/xxx.xlsx (normalize to 'embeddings/xxx.xlsx')
          if ($target -notmatch '^\.\./embeddings/.+') { continue }
          $norm = $target -replace '^\.\./',''
          # Find the ZIP entry for this embedding
          $entry = $zip.Entries | Where-Object { $_.FullName -ieq $norm }
          if (-not $entry) { continue }

          if ($entry.Name -match '\.(xlsx|xls|xlsb)$') {
            $embeds += $entry
          } else {
            Write-Warning "Skipping non-Excel embedded target '$($entry.FullName)' on page rel '$($prel.FullName)'."
          }
        }

        if ($embeds.Count -gt 0) {
          $pageToEmbeds[$pageFile] = $embeds
        }
      }

      # If nothing found, report and continue
      if ($pageToEmbeds.Count -eq 0) {
        Write-Host "  No direct Excel embeddings found in $($vsdx.Name)."
        continue
      }

      # Create output workbook
      $outBase = [IO.Path]::GetFileNameWithoutExtension($vsdx.Name)
      $outPath = Join-Path $OutputDir ($outBase + '.xlsx')

      if ((Test-Path $outPath) -and -not $Overwrite) {
        Write-Warning "Output exists: '$outPath'. Use -Overwrite to replace. Skipping this Visio."
        continue
      }

      # Make a brand new workbook with one empty sheet, we'll delete/replace it later
      $wbOut = $excel.Workbooks.Add()
      $report = New-Object System.Collections.Generic.List[Object]
      try {
        # Remove default sheets lazily after first add to avoid name issues
        $defaultSheetsRemoved = $false

        foreach ($kv in $pageToEmbeds.GetEnumerator() | Sort-Object Key) {
          $pageFile = $kv.Key
          $embeds   = $kv.Value
          $pageName = $pageNameMap[$pageFile]
          if (-not $pageName) {
            # Fallback to file stem if we couldn't map names
            $pageName = [IO.Path]::GetFileNameWithoutExtension($pageFile)
          }

          # Counter per page for suffixing
          $idxOnPage = 0
          foreach ($entry in $embeds) {
            $idxOnPage++

            # Extract embedding to temp file
            $tmpDir = [IO.Path]::GetTempPath()
            $tmpName = [IO.Path]::Combine($tmpDir, ([IO.Path]::GetRandomFileName() + [IO.Path]::GetExtension($entry.Name)))
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $tmpName, $true)

            # Open the embedded workbook read-only and copy FIRST visible worksheet's UsedRange
            $wbIn = $null
            try {
              $wbIn = $excel.Workbooks.Open($tmpName, $false, $true)  # ReadOnly
              # pick first visible sheet
              $srcSheet = $null
              foreach ($s in $wbIn.Worksheets) {
                if ($s.Visible -ne 0) { $srcSheet = $s; break }  # -1/-4142 visible constants; we accept non-hidden
              }
              if (-not $srcSheet) { $srcSheet = $wbIn.Worksheets.Item(1) }

              $used = $srcSheet.UsedRange
              # Prepare destination sheet name
              $baseName = New-SafeName $pageName
              $sheetName = $baseName
              if ($embeds.Count -gt 1) { $sheetName = New-SafeName ("{0}_{1}" -f $baseName, $idxOnPage) }

              # Avoid name collisions
              $finalName = $sheetName
              $attempt = 1
              while ($true) {
                $exists = $false
                foreach ($ds in $wbOut.Worksheets) {
                  if ([string]$ds.Name -eq $finalName) { $exists = $true; break }
                }
                if (-not $exists) { break }
                $attempt++
                $suffix = "_$attempt"
                $finalName = New-SafeName ($sheetName + $suffix)
              }

              # Add destination sheet (after last)
              $dest = $wbOut.Worksheets.Add($null, $wbOut.Worksheets.Item($wbOut.Worksheets.Count))
              $dest.Name = $finalName

              # Paste values + number formats + basic column widths
              # (Using Copy/PasteSpecial is faster and preserves more formatting than cell-by-cell)
              $used.Copy() | Out-Null
              $dest.Range("A1").PasteSpecial(-4163) | Out-Null   # xlPasteValuesAndNumberFormats
              $dest.Range("A1").PasteSpecial(-4122) | Out-Null   # xlPasteFormats
              # Autofit columns
              $dest.UsedRange.Columns.AutoFit() | Out-Null

              # Remove default sheets once we have at least one real sheet
              if (-not $defaultSheetsRemoved) {
                # Delete any leftover default sheets that are not our new dest
                $toDelete = @()
                foreach ($ds in $wbOut.Worksheets) {
                  if ($ds.Name -ne $dest.Name -and $ds.UsedRange.Rows.Count -eq 1 -and $ds.UsedRange.Columns.Count -eq 1 -and [string]::IsNullOrEmpty($ds.Range("A1").Text)) {
                    $toDelete += $ds
                  }
                }
                foreach ($d in $toDelete) { $d.Delete() | Out-Null }
                $defaultSheetsRemoved = $true
              }

              # Report row
              $report.Add([pscustomobject]@{
                VisioFile       = $vsdx.Name
                OutputWorkbook  = [IO.Path]::GetFileName($outPath)
                PageFile        = $pageFile
                PageName        = $pageName
                IndexOnPage     = $idxOnPage
                EmbeddingPath   = $entry.FullName
                OutputSheetName = $finalName
              })
            }
            catch {
              Write-Warning "Failed to import '$($entry.FullName)' from page '$pageName': $($_.Exception.Message)"
            }
            finally {
              if ($wbIn) { $wbIn.Close($false) }
              if (Test-Path $tmpName) { Remove-Item -Path $tmpName -Force -ErrorAction SilentlyContinue }
            }
          } # embeddings
        }   # pages

        # Save output
        if (Test-Path $outPath) {
          if ($Overwrite) { Remove-Item -Path $outPath -Force }
          else { throw "Output exists and -Overwrite not specified: $outPath" }
        }
        $wbOut.SaveAs($outPath, 51)  # 51 = xlOpenXMLWorkbook (.xlsx)
        Write-Host "  Wrote: $outPath"

        # Write CSV report
        $csvPath = Join-Path $OutputDir ($outBase + '_embedding_report.csv')
        $report | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
        Write-Host "  Report: $csvPath"
      }
      finally {
        if ($wbOut) { $wbOut.Close($true) }
      }
    }
    finally {
      $zip.Dispose()
    }
  } # foreach vsdx
}
finally {
  if ($excel) { $excel.Quit(); Release-ComObject $excel }
}
