<#
.SYNOPSIS
    Reads every generated .docx and writes what is actually in it as JSON.

.DESCRIPTION
    This is the half of the test suite that needs Word. It does not judge
    anything - it MEASURES, and writes the measurements to a file. The checks in
    tests/checks/*.ps1 then run against that file as plain data.

    Splitting it this way buys three things:

      * the checks run in milliseconds and can be re-run, edited and debugged
        without opening Word at all;
      * a failure can be investigated after the fact, because the model file is
        still there;
      * a check cannot accidentally depend on Word behaving a particular way at
        the moment it runs.

    What is measured is deliberately the same kind of thing the pagination
    engine measures: which page each element landed on. A test that re-implements
    the engine's arithmetic would only ever confirm that the arithmetic agrees
    with itself.

.PARAMETER InputFolder
    Folder of generated .docx files. Defaults to <repo>/output.

.PARAMETER OutputPath
    Where to write the JSON. Defaults to <repo>/tests/results/document-models.json.
#>
[CmdletBinding()]
param(
    [string]$InputFolder,
    [string]$OutputPath,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $repoRoot 'build\Common.ps1')

if (-not $InputFolder) { $InputFolder = Join-Path $repoRoot 'output' }
if (-not $OutputPath)  { $OutputPath  = Join-Path $repoRoot 'tests\results\document-models.json' }

# --- Word enums ---------------------------------------------------------------
$wdActiveEndPageNumber = 3
$wdStatisticPages      = 2
$wdDoNotSaveChanges    = 0
$wdListNoNumbering     = 0

$STYLE_CATEGORY_HEADING = 'JD Category Heading'

# A slot the data did not reach is re-styled on the way out, so that the unused
# half of the last row loses the panel wash and its brand-coloured top bar and
# prints as clean white space. The harness has to know about both names or it
# would see a seven-category document as having no empty slot at all - and would
# then be unable to tell "correctly blanked" from "silently deleted".
$STYLE_SLOT_BLANK       = 'JD Slot Blank'
$BM_GRID                = 'bmCategoryGrid'
$BM_DISCLAIMER          = 'bmDisclaimer'
$BM_CONSENT             = 'bmEmployeeConsent'

function Get-CleanText {
    param([string]$Raw)
    # Word's control characters: CR ends a paragraph, BEL (7) ends a cell or row,
    # FF (12) is a page break. None of them are content.
    return ($Raw -replace "[\r\a\f\v]", '').Trim()
}

function Get-PageOfRangeStart {
    param([object]$Range, [int]$PageProperty)
    try { return [int]$Range.Characters.First.Information($PageProperty) } catch { return 0 }
}

function Get-PageOfRangeEnd {
    param([object]$Range, [int]$PageProperty)
    try { return [int]$Range.Characters.Last.Information($PageProperty) } catch { return 0 }
}

function Get-DocumentVariable {
    param([object]$Doc, [string]$Name)
    try { return [string]$Doc.Variables.Item($Name).Value } catch { return '' }
}

$docs = @(Get-ChildItem -Path $InputFolder -Filter *.docx -File -ErrorAction SilentlyContinue |
          Sort-Object Name)
if ($docs.Count -eq 0) { throw "No .docx files found in $InputFolder" }

Assert-OfficeFree -ProcessName WINWORD -Force:$Force

$session = New-OfficeSession -ProgId Word.Application
$word = $session.App
$models = @()

try {
    foreach ($file in $docs) {
        Write-Host ("  reading {0}" -f $file.Name)
        $doc = $word.Documents.Open($file.FullName, $false, $true)   # ReadOnly
        try {
            $doc.Repaginate()

            $model = [ordered]@{
                file          = $file.Name
                jobLevel      = Get-DocumentVariable -Doc $doc -Name 'JD_JobLevel'
                categoryCount = [int](Get-DocumentVariable -Doc $doc -Name 'JD_CategoryCount')
                baseGridRows  = [int](Get-DocumentVariable -Doc $doc -Name 'JD_BaseGridRows')
                pageCount     = [int]$doc.ComputeStatistics($wdStatisticPages)
                tableCount    = [int]$doc.Tables.Count
            }

            # ---------------------------------------------------------------
            # Which pages carry visible body text.
            #
            # Headers and footers are not part of Document.Paragraphs, so a page
            # holding only the page number is correctly seen as empty - which is
            # exactly the "blank page" the requirement is about.
            #
            # The same single pass collects stray bullets: a paragraph with list
            # formatting and no text, which prints as a bullet floating in white
            # space.
            # ---------------------------------------------------------------
            $pagesWithText = @{}
            $strayBullets = 0
            foreach ($para in $doc.Paragraphs) {
                $text = Get-CleanText -Raw $para.Range.Text
                $isList = $false
                try { $isList = ($para.Range.ListFormat.ListType -ne $wdListNoNumbering) } catch { }
                if ($text.Length -gt 0) {
                    $p = Get-PageOfRangeStart -Range $para.Range -PageProperty $wdActiveEndPageNumber
                    if ($p -gt 0) { $pagesWithText[$p] = $true }
                }
                elseif ($isList) {
                    $strayBullets++
                }
            }
            $model.pagesWithText = @($pagesWithText.Keys | Sort-Object)
            $model.blankPages = @(1..$model.pageCount | Where-Object { -not $pagesWithText.ContainsKey($_) })
            $model.strayBullets = $strayBullets

            # ---------------------------------------------------------------
            # The responsibility grid, row by row and slot by slot.
            # ---------------------------------------------------------------
            $gridRows = @()
            $gridFound = $false
            if ($doc.Bookmarks.Exists($BM_GRID)) {
                $grid = $doc.Bookmarks.Item($BM_GRID).Range.Tables.Item(1)
                $gridFound = $true
                for ($r = 1; $r -le $grid.Rows.Count; $r++) {
                    $row = $grid.Rows.Item($r)
                    $slots = @()
                    for ($c = 1; $c -le $row.Cells.Count; $c++) {
                        $cell = $row.Cells.Item($c)
                        $styleName = ''
                        try { $styleName = [string]$cell.Range.Paragraphs.Item(1).Style.NameLocal } catch { }
                        if ($styleName -ne $STYLE_CATEGORY_HEADING -and
                            $styleName -ne $STYLE_SLOT_BLANK) { continue }

                        $paraCount = [int]$cell.Range.Paragraphs.Count
                        $headingRange = $cell.Range.Paragraphs.Item(1).Range
                        $headingText = Get-CleanText -Raw $headingRange.Text

                        # "Lead page" is the page the heading plus its first
                        # bullets landed on - the same question the engine's
                        # heading-with-content rule asks.
                        $leadIndex = [math]::Min(3, $paraCount)
                        $leadRange = $cell.Range.Paragraphs.Item($leadIndex).Range

                        $bulletCount = 0
                        for ($p = 2; $p -le $paraCount; $p++) {
                            if ((Get-CleanText -Raw $cell.Range.Paragraphs.Item($p).Range.Text).Length -gt 0) {
                                $bulletCount++
                            }
                        }

                        $slots += [ordered]@{
                            cellIndex    = $c
                            styleName    = $styleName
                            headingText  = $headingText
                            headingPage  = Get-PageOfRangeStart -Range $headingRange -PageProperty $wdActiveEndPageNumber
                            leadPage     = Get-PageOfRangeStart -Range $leadRange -PageProperty $wdActiveEndPageNumber
                            paragraphs   = $paraCount
                            bulletCount  = $bulletCount
                            isEmpty      = ($headingText.Length -eq 0 -and $bulletCount -eq 0)
                        }
                    }

                    $gridRows += [ordered]@{
                        index               = $r
                        allowBreakAcrossPages = [bool]$row.AllowBreakAcrossPages
                        startPage           = Get-PageOfRangeStart -Range $row.Range -PageProperty $wdActiveEndPageNumber
                        endPage             = Get-PageOfRangeEnd  -Range $row.Range -PageProperty $wdActiveEndPageNumber
                        slots               = $slots
                    }
                }
            }
            $model.gridFound = $gridFound
            $model.gridRows = $gridRows

            # ---------------------------------------------------------------
            # Disclaimer and consent.
            # ---------------------------------------------------------------
            if ($doc.Bookmarks.Exists($BM_DISCLAIMER)) {
                $d = $doc.Bookmarks.Item($BM_DISCLAIMER).Range
                $model.disclaimer = [ordered]@{
                    found = $true
                    text  = Get-CleanText -Raw $d.Text
                    page  = Get-PageOfRangeStart -Range $d -PageProperty $wdActiveEndPageNumber
                }
            }
            else {
                $model.disclaimer = [ordered]@{ found = $false; text = ''; page = 0 }
            }

            if ($doc.Bookmarks.Exists($BM_CONSENT)) {
                $c = $doc.Bookmarks.Item($BM_CONSENT).Range
                $model.consent = [ordered]@{
                    found = $true
                    text  = Get-CleanText -Raw $c.Text
                    page  = Get-PageOfRangeStart -Range $c -PageProperty $wdActiveEndPageNumber
                }
            }
            else {
                $model.consent = [ordered]@{ found = $false; text = ''; page = 0 }
            }

            # ---------------------------------------------------------------
            # Profile blocks.
            # ---------------------------------------------------------------
            $profile = [ordered]@{}
            foreach ($pair in @(
                @{ key = 'qualifications'; bm = 'bmQualifications' },
                @{ key = 'experience';     bm = 'bmExperience' },
                @{ key = 'skills';         bm = 'bmSkillsKnowledge' },
                @{ key = 'competencies';   bm = 'bmKeyCompetencies' })) {
                if ($doc.Bookmarks.Exists($pair.bm)) {
                    $r = $doc.Bookmarks.Item($pair.bm).Range
                    $items = 0
                    foreach ($para in $r.Paragraphs) {
                        if ((Get-CleanText -Raw $para.Range.Text).Length -gt 0) { $items++ }
                    }
                    $profile[$pair.key] = [ordered]@{
                        found = $true
                        items = $items
                        page  = Get-PageOfRangeStart -Range $r -PageProperty $wdActiveEndPageNumber
                    }
                }
                else {
                    $profile[$pair.key] = [ordered]@{ found = $false; items = 0; page = 0 }
                }
            }
            $model.profile = $profile

            # ---------------------------------------------------------------
            # The approval block: the LAST table in the document. Every row of
            # it has to be on one page, or somebody signs a page that does not
            # say what they are signing for.
            # ---------------------------------------------------------------
            $approvalPages = @()
            $approvalLabels = @()
            if ($doc.Tables.Count -gt 0) {
                $last = $doc.Tables.Item($doc.Tables.Count)
                for ($r = 1; $r -le $last.Rows.Count; $r++) {
                    $row = $last.Rows.Item($r)
                    $approvalPages += (Get-PageOfRangeStart -Range $row.Range -PageProperty $wdActiveEndPageNumber)
                    $firstCellText = ''
                    try { $firstCellText = Get-CleanText -Raw $row.Cells.Item(1).Range.Text } catch { }
                    $approvalLabels += $firstCellText
                }
            }
            $model.approval = [ordered]@{
                rowCount = $approvalPages.Count
                pages    = $approvalPages
                labels   = $approvalLabels
            }

            # ---------------------------------------------------------------
            # The masthead. It is the first table in the BODY, which is what
            # confines it to page one - so "is it on page 1 and nowhere else" is
            # answerable by asking which page the first table sits on, and
            # confirming the header stories are empty.
            # ---------------------------------------------------------------
            $brandPage = 0
            if ($doc.Tables.Count -gt 0) {
                $brandPage = Get-PageOfRangeStart -Range $doc.Tables.Item(1).Range -PageProperty $wdActiveEndPageNumber
            }
            $headerText = ''
            foreach ($sec in $doc.Sections) {
                foreach ($hf in $sec.Headers) { $headerText += Get-CleanText -Raw $hf.Range.Text }
            }
            $model.branding = [ordered]@{
                firstTablePage  = $brandPage
                headerStoryText = $headerText
            }

            # Any leftover placeholder is a field the generator failed to fill.
            $body = [string]$doc.Content.Text
            $model.unresolvedPlaceholders = @([regex]::Matches($body, '<[A-Z][a-zA-Z ]{2,30}>') |
                                              ForEach-Object { $_.Value } | Select-Object -Unique)

            $models += $model
        }
        finally { $doc.Close($wdDoNotSaveChanges) }
    }
}
finally {
    Close-OfficeSession -Session $session
}

$outDir = Split-Path $OutputPath -Parent
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
$models | ConvertTo-Json -Depth 12 | Set-Content -Path $OutputPath -Encoding UTF8

Write-Host "Document models written: $OutputPath  ($($models.Count) documents)"
