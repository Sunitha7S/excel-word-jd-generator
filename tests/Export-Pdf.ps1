<#
.SYNOPSIS
    Exports generated .docx files to PDF for visual verification.

.DESCRIPTION
    The automated checks in Run-Tests.ps1 read the document's OBJECT MODEL: page
    numbers, row properties, paragraph styles. That catches structural defects,
    but it cannot tell you whether the result looks right. Some things - the
    balance of white space, whether a page reads as deliberate or as an accident
    - only a person looking at a rendered page can judge.

    This script produces the artefacts for that judgement in one pass, so the
    manual verification described in docs/testing.md is a matter of opening a
    folder rather than of clicking through Word thirteen times.

.PARAMETER InputFolder
    Folder of .docx files. Defaults to the repository's output folder.

.PARAMETER OutputFolder
    Where the PDFs go. Defaults to <InputFolder>\pdf.
#>
[CmdletBinding()]
param(
    [string]$InputFolder,
    [string]$OutputFolder,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path $PSScriptRoot -Parent
if (-not $InputFolder)  { $InputFolder  = Join-Path $repoRoot 'output' }
if (-not $OutputFolder) { $OutputFolder = Join-Path $InputFolder 'pdf' }

$wdExportFormatPDF   = 17
$wdDoNotSaveChanges  = 0

$docs = @(Get-ChildItem -Path $InputFolder -Filter *.docx -File -ErrorAction SilentlyContinue)
if ($docs.Count -eq 0) { Write-Warning "No .docx files in $InputFolder"; return }

# Never run two Word automations at once: New-Object -ComObject Word.Application
# can attach to a Word that another script is already driving, and quitting it
# then kills that run mid-document.
. (Join-Path $repoRoot 'build\Common.ps1')
Assert-OfficeFree -ProcessName WINWORD -Force:$Force

if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null }

$session = New-OfficeSession -ProgId Word.Application
$word = $session.App
try {
    foreach ($f in $docs) {
        $pdf = Join-Path $OutputFolder ($f.BaseName + '.pdf')
        $doc = $word.Documents.Open($f.FullName, $false, $true)     # ReadOnly
        try {
            $doc.ExportAsFixedFormat($pdf, $wdExportFormatPDF)
            Write-Host ("  {0,-52} -> {1} page(s)" -f $f.Name, $doc.ComputeStatistics(2))
        }
        finally { $doc.Close($wdDoNotSaveChanges) }
    }
}
finally {
    Close-OfficeSession -Session $session
}

Write-Host "PDFs written to: $OutputFolder"
