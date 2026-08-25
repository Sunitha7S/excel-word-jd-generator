<#
.SYNOPSIS
    Builds everything the generator needs, from source, in the right order.

.DESCRIPTION
    Three artefacts, three sources:

        templates/assets/demo_logo.png   <- build/New-DemoLogo.ps1
        templates/Demo_JD_Template.docx  <- build/Build-Template.ps1
        data/Demo_JD_Database.xlsm       <- data/*.csv  +  src/*.bas  +  src/*.cls

    All three are committed to the repository as well, so that a clone can be
    opened and run without a build step. They are committed as CONVENIENCES; the
    text files are the source of truth, and this script is what proves it - if a
    binary and its sources ever disagree, running this settles the argument.

.PARAMETER Force
    Proceed even if Word or Excel is already running. Read the warning in
    build/Common.ps1 before using it.
#>
[CmdletBinding()]
param([switch]$Force)

$ErrorActionPreference = 'Stop'

$stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

Write-Host '=== 1/3  logo' -ForegroundColor Cyan
& (Join-Path $PSScriptRoot 'New-DemoLogo.ps1')

Write-Host ''
Write-Host '=== 2/3  Word template' -ForegroundColor Cyan
& (Join-Path $PSScriptRoot 'Build-Template.ps1') -Force:$Force

Write-Host ''
Write-Host '=== 3/3  Excel workbook' -ForegroundColor Cyan
& (Join-Path $PSScriptRoot 'Build-Workbook.ps1') -Force:$Force

$stopwatch.Stop()
Write-Host ''
Write-Host ("Build complete in {0:N1} s." -f $stopwatch.Elapsed.TotalSeconds) -ForegroundColor Green
Write-Host 'Next: tests\Run-Tests.ps1'
