<#
.SYNOPSIS
    Runs one macro in the demo workbook and writes what it returned to a file.

.DESCRIPTION
    This script is designed to be launched AS A CHILD PROCESS with a timeout,
    because of a hazard that is specific to driving VBA from outside:

        If the VBA project does not compile, Excel raises a MODAL DIALOG. With
        Excel hidden, nobody can see it and nobody can dismiss it. The macro call
        never returns, and the automation hangs for ever - reporting nothing at
        all, which is the least useful failure mode available.

    Running it in its own process means the caller can give up after a sensible
    interval and end that process, turning an indefinite hang into a test
    failure with a message. Run-Tests.ps1 does exactly that.

    The workbook is closed WITHOUT saving. Generating documents writes a
    timestamp into the sheet's "Last Generated" column, and saving that would
    make every test run dirty the file that is committed to the repository.

.PARAMETER WorkbookPath
    The .xlsm to open.

.PARAMETER Macro
    The macro to call, e.g. GenerateRange or RunUnitTestsHeadless.

.PARAMETER MacroArgs
    Arguments passed to the macro, in order, as ONE comma-separated string
    ("2,17"). A comma-separated string rather than an array because pwsh -File
    binds every argument as a literal string: "-MacroArgs 2 17" would bind only
    the 2 and then complain about a stray positional 17.

.PARAMETER ResultPath
    File to write the macro's return value to. Written even on failure, with the
    error text, so the caller always has something to report.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkbookPath,
    [Parameter(Mandatory)][string]$Macro,
    [string]$MacroArgs = '',
    [Parameter(Mandatory)][string]$ResultPath,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $repoRoot 'build\Common.ps1')

# msoAutomationSecurityLow: enable macros without prompting. Without it a
# workbook opened from outside a trusted location silently loads with macros
# disabled, and every macro call fails with "the macro may not be available".
$msoAutomationSecurityLow = 1

$exitCode = 0
$session = $null

# Delete any earlier result FIRST. If this run hangs and is killed by its
# watchdog, the caller must not find a previous run's output sitting there and
# read it as this one's - which is exactly how a compile error once hid behind a
# stale "51 passed, 0 failed".
Remove-Item -Path $ResultPath -Force -ErrorAction SilentlyContinue

try {
    Assert-OfficeFree -ProcessName EXCEL -Force:$Force

    $session = New-OfficeSession -ProgId Excel.Application
    $excel = $session.App
    $excel.AutomationSecurity = $msoAutomationSecurityLow

    $wb = $excel.Workbooks.Open($WorkbookPath)
    $bookName = Split-Path $WorkbookPath -Leaf

    # The macro is qualified with the workbook name so that the call cannot pick
    # up a same-named macro from some other open workbook.
    $qualified = "'$bookName'!$Macro"

    $argv = @()
    if ($MacroArgs.Trim().Length -gt 0) {
        $argv = @($MacroArgs -split ',' | ForEach-Object {
            $v = $_.Trim()
            # Numeric-looking arguments are passed as numbers: GenerateRange
            # takes Longs, and VBA will not coerce a String into a Long
            # parameter that was declared ByVal As Long.
            if ($v -match '^-?\d+$') { [long]$v } else { $v }
        })
    }

    $result = switch ($argv.Count) {
        0       { $excel.Run($qualified) }
        1       { $excel.Run($qualified, $argv[0]) }
        2       { $excel.Run($qualified, $argv[0], $argv[1]) }
        default { $excel.Run($qualified, $argv[0], $argv[1], $argv[2]) }
    }

    Set-Content -Path $ResultPath -Value ([string]$result) -Encoding UTF8

    # No save: the run stamped "Last Generated" cells, and committing that noise
    # on every test run is not worth the audit trail in a demo workbook.
    $wb.Close($false)
}
catch {
    Set-Content -Path $ResultPath -Encoding UTF8 -Value @"
MACRO FAILED
  workbook : $WorkbookPath
  macro    : $Macro
  error    : $($_.Exception.Message)
"@
    $exitCode = 1
}
finally {
    Close-OfficeSession -Session $session
}

exit $exitCode
