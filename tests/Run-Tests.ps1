<#
.SYNOPSIS
    Runs the whole test suite: VBA unit tests, generation of every demo job
    description, and structural checks against the rendered documents.

.DESCRIPTION
    Four stages, in order, each depending on the one before it:

      1. UNIT     the pure VBA layer - text handling, path resolution, the level
                  lookup, the grid arithmetic. Runs inside Excel, needs no Word,
                  takes a couple of seconds.

      2. GENERATE every row of the demo sheet is turned into a document. This is
                  the only stage that writes anything.

      3. MEASURE  every generated document is opened and its structure recorded
                  as JSON - page numbers, grid rows, slot contents, where the
                  disclaimer and the signatures landed.

      4. CHECK    the rules are asserted against that JSON. No Word, no Excel:
                  fast, repeatable, and re-runnable against a saved model file
                  when something needs investigating.

    Stages 1-3 each run in a CHILD PROCESS with a timeout, because a VBA project
    that fails to compile - or any other unexpected condition - makes Office
    raise a modal dialog that nobody can see and nobody can dismiss. In-process
    that is an indefinite hang. In a child process it is a test failure with a
    message.

    WHAT THIS SUITE CANNOT TELL YOU
    It reads the document's object model, so it can prove that a heading and its
    bullets are on the same page. It cannot tell you whether the page LOOKS
    right - whether the white space reads as deliberate, whether the balance of
    the two columns is pleasant. That judgement needs eyes on a rendered page,
    and docs/testing.md sets out how to do it with tests/Export-Pdf.ps1.

.PARAMETER Build
    Rebuild the template and the workbook from source first.

.PARAMETER SkipGeneration
    Re-measure and re-check the documents already in output/, without
    regenerating them.

.PARAMETER SkipMeasure
    Re-run only the checks, against the model file saved by an earlier run. No
    Office at all, so it takes about a second - which is what makes iterating on
    a check bearable. Implies -SkipGeneration.

.PARAMETER Force
    Proceed even if Word or Excel is already running.
#>
[CmdletBinding()]
param(
    [switch]$Build,
    [switch]$SkipGeneration,
    [switch]$SkipMeasure,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $repoRoot 'build\Common.ps1')

$workbook   = Join-Path $repoRoot 'data\Demo_JD_Database.xlsm'
$template   = Join-Path $repoRoot 'templates\Demo_JD_Template.docx'
$outputDir  = Join-Path $repoRoot 'output'
$resultsDir = Join-Path $repoRoot 'tests\results'
$modelPath  = Join-Path $resultsDir 'document-models.json'
$reportPath = Join-Path $resultsDir 'test-report.md'

if (-not (Test-Path $resultsDir)) { New-Item -ItemType Directory -Force -Path $resultsDir | Out-Null }

if ($SkipMeasure) { $SkipGeneration = $true }

$stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
$stageFailures = @()

function Write-Stage { param([string]$Text) Write-Host ''; Write-Host "== $Text" -ForegroundColor Cyan }

# =============================================================================
# 0. BUILD (optional)
# =============================================================================
if ($Build) {
    Write-Stage 'Building template and workbook'
    & (Join-Path $repoRoot 'build\Build-Template.ps1') -Force:$Force | Out-Host
    & (Join-Path $repoRoot 'build\Build-Workbook.ps1') -Force:$Force | Out-Host
}

foreach ($required in @($workbook, $template)) {
    if (-not (Test-Path $required)) {
        throw "Missing $required. Run build\Build-All.ps1 first, or pass -Build."
    }
}

# =============================================================================
# 1. UNIT TESTS (inside Excel, no Word)
# =============================================================================
$unitResultPath = Join-Path $resultsDir 'unit-tests.txt'
$unitExit = 0
$unitFailed = 0
$unitText = '(skipped)'

if ($SkipMeasure) {
    Write-Stage 'VBA unit tests skipped (-SkipMeasure)'
}
else {
    Write-Stage 'VBA unit tests'
    $unitExit = Invoke-ScriptWithTimeout -ScriptPath (Join-Path $PSScriptRoot 'Invoke-WorkbookMacro.ps1') `
        -ScriptArgs @('-WorkbookPath', $workbook, '-Macro', 'RunUnitTestsHeadless',
                      '-ResultPath', $unitResultPath) `
        -TimeoutSeconds 180
    $unitText = if (Test-Path $unitResultPath) { Get-Content $unitResultPath -Raw } else { '(no output)' }
}

if (-not $SkipMeasure) {
if ($unitExit -eq 124) {
    $unitFailed = 1
    Write-Host '   timed out - the VBA project probably does not compile'
}
elseif ($unitText -match '(\d+)\s+passed,\s+(\d+)\s+failed') {
    $unitPassed = [int]$Matches[1]
    $unitFailed = [int]$Matches[2]
    Write-Host "   $unitPassed passed, $unitFailed failed"
}
else {
    $unitFailed = 1
    Write-Host '   could not parse the unit test output'
}
if ($unitExit -ne 0) {
    $unitFailed++
    $stageFailures += "unit tests exited $unitExit (124 = timed out; the VBA project probably does not compile)"
}
if ($unitFailed -gt 0) { ($unitText -split "`n" | Select-String -Pattern '^FAIL') | ForEach-Object { Write-Host "   $_" } }
}

# =============================================================================
# 2. GENERATE
# =============================================================================
if (-not $SkipGeneration) {
    Write-Stage 'Generating every demo job description'

    # Start from an empty output folder so a document left over from an earlier
    # run cannot be measured as though this run had produced it.
    Get-ChildItem -Path $outputDir -Filter *.docx -File -ErrorAction SilentlyContinue |
        Remove-Item -Force -ErrorAction SilentlyContinue

    $genResultPath = Join-Path $resultsDir 'generation.txt'
    $genExit = Invoke-ScriptWithTimeout -ScriptPath (Join-Path $PSScriptRoot 'Invoke-WorkbookMacro.ps1') `
        -ScriptArgs @('-WorkbookPath', $workbook, '-Macro', 'GenerateRange',
                      '-MacroArgs', '2,10000', '-ResultPath', $genResultPath) `
        -TimeoutSeconds 600

    $genText = if (Test-Path $genResultPath) { Get-Content $genResultPath -Raw } else { '(no output)' }
    Write-Host ($genText -split "`n" | Select-Object -First 3)
    if ($genExit -ne 0) {
        $stageFailures += "generation exited $genExit (124 = timed out; check for a modal dialog behind a hidden Excel)"
    }
    if ($genText -match '(\d+)\s+generated,\s+(\d+)\s+failed') {
        if ([int]$Matches[2] -gt 0) { $stageFailures += "$($Matches[2]) document(s) failed to generate" }
    }
    else {
        $stageFailures += 'generation produced no parsable summary'
    }

    # The count on disk is the count that matters. A summary claiming success
    # while the folder is empty means the run died after reporting.
    $produced = @(Get-ChildItem -Path $outputDir -Filter *.docx -File -ErrorAction SilentlyContinue).Count
    Write-Host "   $produced document(s) on disk"
    if ($produced -eq 0) { $stageFailures += 'generation produced no documents' }
}
else {
    Write-Stage 'Generation skipped; using the documents already in output/'
}

# =============================================================================
# 3. MEASURE
# =============================================================================
if ($SkipMeasure) {
    Write-Stage 'Measurement skipped; re-using the saved document model'
}
else {
    Write-Stage 'Reading the generated documents'
    $measureExit = Invoke-ScriptWithTimeout -ScriptPath (Join-Path $PSScriptRoot 'Get-DocumentModel.ps1') `
        -ScriptArgs @('-InputFolder', $outputDir, '-OutputPath', $modelPath) `
        -TimeoutSeconds 1800
    if ($measureExit -ne 0) { $stageFailures += "measurement exited $measureExit" }
}
if (-not (Test-Path $modelPath)) { throw "No document model was produced; cannot run the checks." }

$models = @(Get-Content $modelPath -Raw | ConvertFrom-Json)
Write-Host "   $($models.Count) document(s) measured"

# =============================================================================
# 4. CHECK
# =============================================================================
Write-Stage 'Checking the rules'

# The checks read the SAME configuration the generator read. Duplicating the
# expected values here would only prove that two copies of a number agree.
$levelCategories = @{}
Import-Csv (Join-Path $repoRoot 'data\demo_level_config.csv') | ForEach-Object {
    $levelCategories[[string]$_.'Job Level'] = [int]$_.Categories
}
$settings = @{}
Import-Csv (Join-Path $repoRoot 'data\demo_settings.csv') | ForEach-Object {
    $settings[[string]$_.Key] = [string]$_.Value
}

$context = [pscustomobject]@{
    LevelCategories       = $levelCategories
    MinLeadParagraphs     = [int]($settings['MinLeadParagraphs'])
    OverflowStartsNewPage = ($settings['OverflowStartsNewPage'] -match '^(?i)true|yes|1$')
}

. (Join-Path $PSScriptRoot 'checks\_Shared.ps1')
$checkFiles = @(Get-ChildItem (Join-Path $PSScriptRoot 'checks') -Filter 'test_*.ps1' -File | Sort-Object Name)
foreach ($f in $checkFiles) { . $f.FullName }

$allResults = @()
foreach ($fn in @(Get-Command -CommandType Function -Name 'Check-*' | Sort-Object Name)) {
    $allResults += @(& $fn.Name -Models $models -Context $context)
}

$passed = @($allResults | Where-Object { $_.Passed })
$failed = @($allResults | Where-Object { -not $_.Passed })

foreach ($group in ($allResults | Group-Object Check | Sort-Object Name)) {
    $groupFailed = @($group.Group | Where-Object { -not $_.Passed })
    $status = if ($groupFailed.Count -eq 0) { 'PASS' } else { "FAIL ($($groupFailed.Count))" }
    Write-Host ("   {0,-24} {1,4} assertions  {2}" -f $group.Name, $group.Count, $status)
}

if ($failed.Count -gt 0) {
    Write-Host ''
    Write-Host 'Failures:' -ForegroundColor Red
    foreach ($f in $failed) { Write-Host ("   [{0}] {1}`n        {2}" -f $f.Check, $f.Case, $f.Detail) }
}

# =============================================================================
# REPORT
# =============================================================================
$stopwatch.Stop()
$lines = @()
$lines += '# Test report'
$lines += ''
$lines += "Generated documents: $($models.Count)"
$lines += "Assertions: $($allResults.Count) - $($passed.Count) passed, $($failed.Count) failed"
$lines += "VBA unit tests: $($unitText -split "`n" | Select-Object -First 1)"
$lines += "Elapsed: $([math]::Round($stopwatch.Elapsed.TotalSeconds, 1)) s"
$lines += ''
$lines += '## By check'
$lines += ''
$lines += '| Check | Assertions | Failed |'
$lines += '|---|---:|---:|'
foreach ($group in ($allResults | Group-Object Check | Sort-Object Name)) {
    $groupFailed = @($group.Group | Where-Object { -not $_.Passed }).Count
    $lines += "| $($group.Name) | $($group.Count) | $groupFailed |"
}
$lines += ''
$lines += '## Documents'
$lines += ''
$lines += '| Document | Level | Categories | Pages | Blank pages |'
$lines += '|---|---|---:|---:|---|'
foreach ($m in ($models | Sort-Object file)) {
    $blank = if (@($m.blankPages).Count -eq 0) { 'none' } else { (@($m.blankPages) -join ', ') }
    $lines += "| $($m.file) | $($m.jobLevel) | $($m.categoryCount) | $($m.pageCount) | $blank |"
}
if ($failed.Count -gt 0) {
    $lines += ''
    $lines += '## Failures'
    $lines += ''
    foreach ($f in $failed) { $lines += "- **$($f.Check)** - $($f.Case): $($f.Detail)" }
}
if ($stageFailures.Count -gt 0) {
    $lines += ''
    $lines += '## Stage problems'
    $lines += ''
    foreach ($s in $stageFailures) { $lines += "- $s" }
}
$lines | Set-Content -Path $reportPath -Encoding UTF8

Write-Host ''
Write-Host ("{0} assertions: {1} passed, {2} failed  ({3:N1} s)" -f `
    $allResults.Count, $passed.Count, $failed.Count, $stopwatch.Elapsed.TotalSeconds)
Write-Host "Report: $reportPath"

if ($failed.Count -gt 0 -or $unitFailed -gt 0 -or $stageFailures.Count -gt 0) { exit 1 }
exit 0
