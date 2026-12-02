<#
.SYNOPSIS
Render page PNGs and optionally update Word fields on a copy.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Docx,
    [Parameter(Mandatory)][string]$OutputDir,
    [string]$PdfToPpm = 'pdftoppm',
    [ValidateRange(100, 400)][int]$Dpi = 160,
    [ValidateRange(0, 10000)][int]$MaxPages = 0,
    [switch]$PreserveFields,
    [string]$Checks
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
$source = (Resolve-Path -LiteralPath $Docx).Path
$spec = $null
$specHash = $null
if ($Checks) {
    $spec = Get-Content -LiteralPath $Checks -Raw -Encoding UTF8 | ConvertFrom-Json
    $specHash = (Get-FileHash -LiteralPath $Checks -Algorithm SHA256).Hash.ToLowerInvariant()
    if (-not ($spec.cover -or $spec.body -or $spec.toc)) {
        throw 'Word checks require a cover, body, or TOC expectation.'
    }
}
$rasterizer = 'pdftoppm'
$pythonExe = $null
if (-not (Get-Command $PdfToPpm -ErrorAction SilentlyContinue)) {
    foreach ($candidate in @('python', 'python3', 'py')) {
        $found = Get-Command $candidate -ErrorAction SilentlyContinue
        if (-not $found) { continue }
        $null = & $found.Source -c "import fitz" 2>&1
        if ($LASTEXITCODE -eq 0) {
            $rasterizer = 'pymupdf'
            $pythonExe = $found.Source
            break
        }
    }
    if ($rasterizer -ne 'pymupdf') {
        throw "No PDF rasterizer found. Install Poppler so pdftoppm is on PATH, install PyMuPDF (python -m pip install pymupdf), or pass -PdfToPpm with the full path to pdftoppm."
    }
}
$out = [IO.Path]::GetFullPath($OutputDir)
$null = New-Item -ItemType Directory -Path $out -Force
$stem = [IO.Path]::GetFileNameWithoutExtension($source)
$suffix = if ($PreserveFields) { 'render-copy' } else { 'updated' }
$copy = Join-Path $out "$stem.$suffix.docx"
$pdf = Join-Path $out "$stem.pdf"
$receipt = Join-Path $out "$stem.word-checks.json"
if ((Test-Path -LiteralPath $copy) -or (Test-Path -LiteralPath $pdf) -or
    (Test-Path -LiteralPath $receipt) -or (Get-ChildItem -LiteralPath $out -Filter 'page-*.png' -File)) {
    throw 'Use an output directory with no prior render files.'
}

# The source is only read by Copy-Item. Word opens the separate copy.
Copy-Item -LiteralPath $source -Destination $copy
$app = $null
$doc = $null
$updateFieldsAtPrint = $null
$updateLinksAtPrint = $null
$results = [System.Collections.Generic.List[object]]::new()

function Add-Result($id, $status, $detail) {
    $results.Add([pscustomobject]@{ id = $id; status = $status; detail = $detail })
}

function Find-Page($document, [string]$literal) {
    if ([string]::IsNullOrWhiteSpace($literal) -or $literal.Contains('^')) {
        throw 'Use a nonempty literal Word locator without Find control codes.'
    }
    $location = $null
    foreach ($paragraph in $document.Paragraphs) {
        $range = $paragraph.Range.Duplicate
        $visible = $range.Text
        if (!$visible -or !$visible.Contains($literal)) { continue }
        $insideToc = $false
        foreach ($toc in $document.TablesOfContents) {
            if ($range.Start -ge $toc.Range.Start -and $range.Start -lt $toc.Range.End) {
                $insideToc = $true
                break
            }
        }
        if ($insideToc) { continue }
        if ($location -or $visible.IndexOf($literal) -ne $visible.LastIndexOf($literal)) { return }
        $start = $range.Start
        $end = $range.End
        $finder = $range.Find
        $finder.ClearFormatting()
        if (!$finder.Execute($literal, $true, $false, $false, $false, $false, $true, 0, $false) -or
            $range.Start -lt $start -or $range.End -gt $end) { return }
        $range.Collapse(1)
        $location = [pscustomobject]@{ Physical = $range.Information(3); Displayed = $range.Information(1) }
    }
    $location
}

function Test-WordLayout($document, $expectation) {
    if ($expectation.cover) {
        if ([int]$expectation.cover.page -lt 1 -or
            (!$expectation.cover.date -and !$expectation.cover.date_not_applicable)) {
            throw 'Specify cover.page and cover.date, or give a reason in cover.date_not_applicable.'
        }
        $locators = @($expectation.cover.contains) + @($expectation.cover.date)
        foreach ($locator in $locators | Where-Object { $_ } | Select-Object -Unique) {
            $location = Find-Page $document $locator
            $ok = $location -and $location.Physical -eq $expectation.cover.page
            $detail = if ($location) { "'$locator': physical page $($location.Physical), expected $($expectation.cover.page)" }
                      else { "'$locator': absent or ambiguous" }
            Add-Result 'cover' $(if ($ok) { 'PASS' } else { 'FAIL' }) $detail
        }
        if (!($locators | Where-Object { $_ })) {
            Add-Result 'cover' 'MANUAL_REQUIRED' 'Visually confirm the page containing the cover.'
        }
    }
    if ($expectation.body) {
        if ([int]$expectation.body.physical -lt 1 -or [int]$expectation.body.displayed -lt 1) {
            throw 'Specify positive body.physical and body.displayed page numbers.'
        }
        $location = Find-Page $document $expectation.body.heading
        $ok = $location -and $location.Physical -eq $expectation.body.physical -and $location.Displayed -eq $expectation.body.displayed
        $detail = if ($location) { "Physical page $($location.Physical), displayed $($location.Displayed); expected $($expectation.body.physical)/$($expectation.body.displayed)" }
                  else { 'Body heading was absent or ambiguous' }
        Add-Result 'body' $(if ($ok) { 'PASS' } else { 'FAIL' }) $detail
    }
    if ($expectation.toc) {
        if ($document.TablesOfContents.Count -eq 0) {
            Add-Result 'toc' 'FAIL' 'No native Word TOC'
        }
        foreach ($toc in $document.TablesOfContents) {
            $count = 0
            foreach ($paragraph in $toc.Range.Paragraphs) {
                $range = $paragraph.Range
                $line = ($range.Text -replace '[\r\x07]+$', '').Trim()
                if (!$line) { continue }
                $count++
                if ($range.Hyperlinks.Count -lt 1) {
                    Add-Result 'toc' 'FAIL' "TOC entry has no jump target: $line"
                    continue
                }
                $jump = $range.Hyperlinks.Item(1).SubAddress
                if (!$jump -or !$document.Bookmarks.Exists($jump)) {
                    Add-Result 'toc' 'FAIL' "Unresolved bookmark for TOC entry: $line"
                    continue
                }
                $destination = $document.Bookmarks.Item($jump).Range.Duplicate
                $heading = ($destination.Paragraphs.Item(1).Range.Text -replace '[\r\x07]+$', '').Trim()
                $destination.Collapse(1)
                $physical = $destination.Information(3)
                $display = $destination.Information(1)
                if ($line -notmatch '^(?<title>.+)\t(?<page>\d+)$') {
                    Add-Result 'toc' 'MANUAL_REQUIRED' "Compare the rendered TOC entry with physical page $physical, Word page ${display}: $line"
                    continue
                }
                $matchTitle = $Matches.title.Trim()
                $matchPage = [int]$Matches.page
                if ($matchTitle -ne $heading) {
                    Add-Result 'toc' 'MANUAL_REQUIRED' "Check title or automatic heading numbering against the target: '$matchTitle' / '$heading'"
                }
                Add-Result 'toc' $(if ($matchPage -eq $display) { 'PASS' } else { 'FAIL' }) "TOC '$matchTitle': $matchPage; target physical page $physical, Word page $display"
            }
            if (!$count) { Add-Result 'toc' 'FAIL' 'TOC has no displayed entries' }
        }
    }
}

try {
    $app = New-Object -ComObject Word.Application
    $wordVersion = $app.Version
    $app.Visible = $false
    $app.DisplayAlerts = 0
    $app.AutomationSecurity = 3
    if ($PreserveFields) {
        $updateFieldsAtPrint = $app.Options.UpdateFieldsAtPrint
        $updateLinksAtPrint = $app.Options.UpdateLinksAtPrint
        $app.Options.UpdateFieldsAtPrint = $false
        $app.Options.UpdateLinksAtPrint = $false
    }
    $doc = $app.Documents.Open($copy, $false, [bool]$PreserveFields, $false)
    if (!$PreserveFields) {
        # Update SEQ before REF so forward references see the newly assigned numbers.
        foreach ($field in $doc.Fields) {
            if ($field.Code.Text -match '^\s*SEQ\s') {
                $null = $field.Update()
            }
        }
        $null = $doc.Fields.Update()
        foreach ($story in $doc.StoryRanges) {
            $range = $story
            while ($null -ne $range) {
                if ($range.StoryType -ne 1) {
                    $null = $range.Fields.Update()
                }
                $range = $range.NextStoryRange
            }
        }
        foreach ($toc in $doc.TablesOfContents) {
            $toc.Update()
        }
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) {
            $toc.UpdatePageNumbers()
        }
    }
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2)
    if (!$PreserveFields) {
        $doc.Save()
    }
    $doc.ExportAsFixedFormat($pdf, 17)
    if ($spec) { Test-WordLayout $doc $spec }
}
finally {
    if ($null -ne $doc) {
        $doc.Close(0)
        $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
    }
    if ($null -ne $app) {
        if ($null -ne $updateFieldsAtPrint) {
            $app.Options.UpdateFieldsAtPrint = $updateFieldsAtPrint
        }
        if ($null -ne $updateLinksAtPrint) {
            $app.Options.UpdateLinksAtPrint = $updateLinksAtPrint
        }
        $app.Quit(0)
        $null = [Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
}

if ($rasterizer -eq 'pdftoppm') {
    & $PdfToPpm -r $Dpi -png $pdf (Join-Path $out 'page')
    if ($LASTEXITCODE -ne 0) {
        throw "pdftoppm exited with code $LASTEXITCODE."
    }
}
else {
    $rasterScript = Join-Path $PSScriptRoot 'pdf_to_png.py'
    & $pythonExe -X utf8 $rasterScript $pdf $out $Dpi
    if ($LASTEXITCODE -ne 0) {
        throw "PyMuPDF rasterizer exited with code $LASTEXITCODE."
    }
}
$rendered = @(Get-ChildItem -LiteralPath $out -Filter 'page-*.png' -File).Count
if ($rendered -ne $pages) {
    throw "Word reported $pages pages, but the PDF rasterizer produced $rendered."
}
if ($spec) {
    if ($MaxPages -gt 0) {
        Add-Result 'page_limit' $(if ($pages -le $MaxPages) { 'PASS' } else { 'FAIL' }) "Word rendered $pages pages, limit $MaxPages"
    }
    $pageHashes = @{}
    foreach ($page in Get-ChildItem -LiteralPath $out -Filter 'page-*.png' -File) {
        if ($page.BaseName -match '^page-(\d+)$') {
            $pageHashes[[string][int]$Matches[1]] = (Get-FileHash -LiteralPath $page.FullName).Hash.ToLowerInvariant()
        }
    }
    [pscustomobject]@{
        docx_sha256 = (Get-FileHash -LiteralPath $copy).Hash.ToLowerInvariant()
        checks_sha256 = $specHash
        renderer = "Microsoft Word $wordVersion"
        dpi = $Dpi
        preserved_fields = [bool]$PreserveFields
        pages = $pages
        pdf_name = [IO.Path]::GetFileName($pdf)
        pdf_sha256 = (Get-FileHash -LiteralPath $pdf).Hash.ToLowerInvariant()
        page_sha256 = $pageHashes
        results = $results.ToArray()
    } | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $receipt -Encoding UTF8
}
$updatedDocx = $null
if (!$PreserveFields) { $updatedDocx = $copy }
$wordChecks = $null
if ($spec) { $wordChecks = $receipt }
[pscustomobject]@{
    RenderDocx = $copy
    UpdatedDocx = $updatedDocx
    Pdf = $pdf
    Pages = $pages
    RenderedPages = $rendered
    WithinLimit = ($MaxPages -eq 0 -or $pages -le $MaxPages)
    WordChecks = $wordChecks
}
if ($MaxPages -gt 0 -and $pages -gt $MaxPages) {
    throw "Page limit exceeded: $pages > $MaxPages."
}
