<#
    Shared helpers for the check scripts.

    Every check is a function named Check-* that takes the array of document
    models and a context object, and RETURNS result records. It prints nothing
    and it decides nothing about how failures are reported - Run-Tests.ps1 owns
    that. A check that wrote to the console could not be reused by a different
    runner, and a check that threw would take the rest of the suite with it.
#>

function New-CheckResult {
    param(
        [Parameter(Mandatory)][string]$Check,
        [Parameter(Mandatory)][string]$Case,
        [Parameter(Mandatory)][bool]$Passed,
        [string]$Detail = ''
    )
    return [pscustomobject]@{
        Check  = $Check
        Case   = $Case
        Passed = $Passed
        Detail = $Detail
    }
}

# Slots that actually carry a category, in reading order across the whole grid.
function Get-PopulatedSlots {
    param([object]$Model)
    $out = @()
    foreach ($row in $Model.gridRows) {
        foreach ($slot in $row.slots) {
            if (-not $slot.isEmpty) {
                $out += [pscustomobject]@{
                    Row         = $row.index
                    CellIndex   = $slot.cellIndex
                    HeadingText = $slot.headingText
                    HeadingPage = $slot.headingPage
                    LeadPage    = $slot.leadPage
                    BulletCount = $slot.bulletCount
                    Paragraphs  = $slot.paragraphs
                }
            }
        }
    }
    return $out
}

function Get-EmptySlots {
    param([object]$Model)
    $out = @()
    foreach ($row in $Model.gridRows) {
        foreach ($slot in $row.slots) {
            if ($slot.isEmpty) {
                $out += [pscustomobject]@{ Row = $row.index; CellIndex = $slot.cellIndex }
            }
        }
    }
    return $out
}

# How many slots one grid row provides, read from the document rather than
# assumed - the same way the engine reads it.
function Get-SlotsPerRow {
    param([object]$Model)
    if (-not $Model.gridRows -or $Model.gridRows.Count -eq 0) { return 0 }
    return @($Model.gridRows[0].slots).Count
}

function Get-LastContentPage {
    param([object]$Model)
    $pages = @($Model.gridRows | ForEach-Object { $_.endPage } | Where-Object { $_ -gt 0 })
    if ($pages.Count -eq 0) { return 0 }
    return ($pages | Measure-Object -Maximum).Maximum
}
