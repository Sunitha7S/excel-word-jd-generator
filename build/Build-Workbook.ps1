<#
.SYNOPSIS
    Builds data/Demo_JD_Database.xlsm from the CSVs in data/ and the VBA in src/.

.DESCRIPTION
    The workbook is a BUILD ARTEFACT, not a source file. Its real sources are:

        data/demo_jobs.csv          the job descriptions
        data/demo_level_config.csv  job level -> category count
        data/demo_settings.csv      paths and pagination policy
        src/*.bas, src/*.cls        the code
        tests/modUnitTests.bas      the in-workbook unit tests

    Keeping it that way is what makes the project reviewable: a change to the
    generator shows up as a readable diff, not as a new binary. The .xlsm is
    committed as well, purely so that somebody cloning the repository can double
    click and run without needing the build step first.

.PARAMETER OutputPath
    Where to write the workbook. Defaults to data/Demo_JD_Database.xlsm.

.NOTES
    REQUIRES: Excel's "Trust access to the VBA project object model"
      File > Options > Trust Center > Trust Center Settings > Macro Settings
    Without it, Excel refuses to expose VBProject and the code cannot be
    imported. The script detects this and says so, rather than failing with an
    HRESULT.
#>
[CmdletBinding()]
param(
    [string]$OutputPath,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'Common.ps1')

$repoRoot = Split-Path $PSScriptRoot -Parent
if (-not $OutputPath) { $OutputPath = Join-Path $repoRoot 'data\Demo_JD_Database.xlsm' }

$csvJobs     = Join-Path $repoRoot 'data\demo_jobs.csv'
$csvLevels   = Join-Path $repoRoot 'data\demo_level_config.csv'
$csvSettings = Join-Path $repoRoot 'data\demo_settings.csv'

foreach ($f in @($csvJobs, $csvLevels, $csvSettings)) {
    if (-not (Test-Path $f)) { throw "Missing demo data file: $f" }
}

# ---------------------------------------------------------------- Excel enums
$xlOpenXMLWorkbookMacroEnabled = 52
$xlWorkbookNormal              = 51
$xlSolid                       = 1
$xlTop                         = -4160
$xlLeft                        = -4131
$xlCenter                      = -4108
$xlEdgeBottom                  = 9
$xlContinuous                  = 1
$xlThin                        = 2
$msoShapeRoundedRectangle      = 5
$msoTrue                       = -1

# The same palette the template uses (see build\Build-Template.ps1), so the
# workbook an operator works in and the document it produces look like one
# product rather than two.
function ConvertTo-XlColor([int]$r, [int]$g, [int]$b) { return ($b * 65536) + ($g * 256) + $r }
$colHeaderBg = ConvertTo-XlColor  36  51  58    # #24333A  heading row
$colHeaderFg = ConvertTo-XlColor 255 255 255
$colAccent   = ConvertTo-XlColor  47  90  99    # #2F5A63  brand
$colWash     = ConvertTo-XlColor 234 241 242    # #EAF1F2  label wash
$colInk      = ConvertTo-XlColor  36  51  58    # #24333A  body text
$colMuted    = ConvertTo-XlColor 120 134 143    # #78868F  secondary text

Assert-OfficeFree -ProcessName EXCEL -Force:$Force

Write-Host 'Building the demo workbook...'

$session = New-OfficeSession -ProgId Excel.Application
$excel = $session.App

try {
    # A brand new workbook may come with one sheet or three, depending on the
    # user's Excel options. Force it to one so the script's sheet handling is
    # deterministic on any machine.
    $previousSheetCount = $excel.SheetsInNewWorkbook
    $excel.SheetsInNewWorkbook = 1
    $wb = $excel.Workbooks.Add()
    $excel.SheetsInNewWorkbook = $previousSheetCount

    # ------------------------------------------------------------------
    # Does this machine allow the VBA project to be written to?
    # ------------------------------------------------------------------
    try {
        $null = $wb.VBProject.Name
    }
    catch {
        throw ("Excel will not expose the VBA project. Enable " +
               "File > Options > Trust Center > Trust Center Settings > Macro Settings > " +
               "'Trust access to the VBA project object model', then run this script again.")
    }

    # ==================================================================
    # SHEET HELPERS
    # ==================================================================
    function Write-CsvToSheet {
        param([object]$Sheet, [string]$CsvPath)

        $rows = @(Import-Csv -Path $CsvPath)
        if ($rows.Count -eq 0) { throw "No rows in $CsvPath" }

        $columns = @($rows[0].psobject.Properties.Name)
        $rowCount = $rows.Count + 1          # + header
        $colCount = $columns.Count

        # One assignment for the whole block. Writing cell by cell would be
        # 16 x 30 = 480 COM round trips for the jobs sheet alone.
        $block = New-Object 'object[,]' $rowCount, $colCount
        for ($c = 0; $c -lt $colCount; $c++) { $block[0, $c] = $columns[$c] }
        for ($r = 0; $r -lt $rows.Count; $r++) {
            for ($c = 0; $c -lt $colCount; $c++) {
                # The parentheses are load-bearing: PowerShell's comma operator
                # binds tighter than "+", so $block[$r + 1, $c] is parsed as
                # $block[$r + (1, $c)] and fails with a message about op_Addition
                # that names neither the index nor the array.
                $block[($r + 1), $c] = [string]$rows[$r].($columns[$c])
            }
        }

        $target = $Sheet.Range($Sheet.Cells(1, 1), $Sheet.Cells($rowCount, $colCount))
        $target.Value2 = $block
        return [pscustomobject]@{ Rows = $rowCount; Cols = $colCount; Headers = $columns }
    }

    function Format-HeaderRow {
        param([object]$Sheet, [int]$ColCount)
        $hdr = $Sheet.Range($Sheet.Cells(1, 1), $Sheet.Cells(1, $ColCount))
        $hdr.Font.Bold = $true
        $hdr.Font.Color = $colHeaderFg
        $hdr.Font.Name = 'Segoe UI'
        $hdr.Font.Size = 9
        $hdr.Interior.Pattern = $xlSolid
        $hdr.Interior.Color = $colHeaderBg
        $hdr.VerticalAlignment = $xlCenter
        $hdr.HorizontalAlignment = $xlLeft
        $hdr.WrapText = $true
        $Sheet.Rows.Item(1).RowHeight = 30
    }

    function Set-SheetBaseFont {
        param([object]$Sheet)
        $Sheet.Cells.Font.Name = 'Segoe UI'
        $Sheet.Cells.Font.Size = 9
        $Sheet.Cells.Font.Color = $colInk
    }

    function Freeze-TopRow {
        param([object]$Excel, [object]$Sheet)
        try {
            $Sheet.Activate()
            $Excel.ActiveWindow.FreezePanes = $false
            $Excel.ActiveWindow.SplitRow = 1
            $Excel.ActiveWindow.SplitColumn = 0
            $Excel.ActiveWindow.FreezePanes = $true
        }
        catch {
            # Freezing needs a window; not worth failing a build over.
            Write-Verbose "Could not freeze panes on $($Sheet.Name): $($_.Exception.Message)"
        }
    }

    # ==================================================================
    # SHEET 1 - Job Descriptions
    # ==================================================================
    $wsJobs = $wb.Worksheets.Item(1)
    $wsJobs.Name = 'Job Descriptions'
    Set-SheetBaseFont -Sheet $wsJobs
    $jobsInfo = Write-CsvToSheet -Sheet $wsJobs -CsvPath $csvJobs
    Format-HeaderRow -Sheet $wsJobs -ColCount $jobsInfo.Cols

    $body = $wsJobs.Range($wsJobs.Cells(2, 1), $wsJobs.Cells($jobsInfo.Rows, $jobsInfo.Cols))
    $body.WrapText = $true
    $body.VerticalAlignment = $xlTop
    for ($r = 2; $r -le $jobsInfo.Rows; $r++) { $wsJobs.Rows.Item($r).RowHeight = 92 }

    # Narrow key columns, wide prose columns. Set from the header text so the
    # layout follows the data rather than a list of magic column numbers.
    for ($c = 1; $c -le $jobsInfo.Cols; $c++) {
        $name = [string]$jobsInfo.Headers[$c - 1]
        $width = switch -Wildcard ($name) {
            'Job Level'        { 10 }
            'Job Title'        { 26 }
            'Department'       { 16 }
            'Job Family'       { 16 }
            'Reports To'       { 20 }
            'Location'         { 18 }
            '*Responsibilities' { 46 }
            '*Name'            { 22 }
            'Last Generated'   { 34 }
            default            { 38 }
        }
        $wsJobs.Columns.Item($c).ColumnWidth = $width
    }
    $wsJobs.Range($wsJobs.Cells(1, 1), $wsJobs.Cells($jobsInfo.Rows, $jobsInfo.Cols)).AutoFilter() | Out-Null
    Freeze-TopRow -Excel $excel -Sheet $wsJobs

    function Add-MacroButton {
        param([object]$Sheet, [double]$Left, [double]$Top, [double]$Width, [double]$Height,
              [string]$Caption, [string]$Macro, [int]$FillColor)
        $shp = $Sheet.Shapes.AddShape($msoShapeRoundedRectangle, $Left, $Top, $Width, $Height)
        $shp.Fill.ForeColor.RGB = $FillColor
        $shp.Line.Visible = $false
        $shp.Shadow.Visible = $false
        $tf = $shp.TextFrame2
        $tf.TextRange.Text = $Caption
        $tf.TextRange.Font.Size = 10
        $tf.TextRange.Font.Bold = $msoTrue
        $tf.TextRange.Font.Name = 'Segoe UI'
        $tf.TextRange.Font.Fill.ForeColor.RGB = $colHeaderFg
        $tf.VerticalAnchor = 3          # msoAnchorMiddle
        $shp.OnAction = $Macro
        return $shp
    }

    # ------------------------------------------------------------------
    # THE CONTROL STRIP, TOP LEFT OF THE DATA SHEET
    #
    # This is where an operator expects to find it: the sheet they are already
    # looking at, above the rows they are choosing between. The workflow is
    #
    #     click anywhere in the row for the level you want  ->  Generate JD
    #
    # so the button needs no dropdown of its own - the SELECTION is the input,
    # and the row already carries the job level that decides the document's
    # shape. GenerateSelectedJD reads ActiveCell.Row and refuses politely if the
    # cursor is on the header row or on another sheet.
    #
    # A floating shape is used rather than a Forms control because a shape's
    # fill, font and corner radius are all settable from the build script, so
    # the workbook's look is reproducible from source like everything else.
    #
    # The headings stay in row 1 - modExcelReader locates every field by the text
    # in row 1, and moving them would be a code change, not a cosmetic one.
    # Instead row 1 is made tall enough to hold the buttons in its upper band
    # with the heading text bottom-aligned underneath, so the control strip sits
    # at the top left of the data without hiding a single column heading.
    # ------------------------------------------------------------------
    $xlBottom = -4107
    $wsJobs.Rows.Item(1).RowHeight = 52
    $wsJobs.Range($wsJobs.Cells(1, 1), $wsJobs.Cells(1, $jobsInfo.Cols)).VerticalAlignment = $xlBottom

    Add-MacroButton -Sheet $wsJobs -Left 5 -Top 4 -Width 104 -Height 24 `
        -Caption 'Generate JD' -Macro 'GenerateSelectedJD' -FillColor $colAccent | Out-Null
    Add-MacroButton -Sheet $wsJobs -Left 115 -Top 4 -Width 132 -Height 24 `
        -Caption 'Generate ALL JDs' -Macro 'GenerateAllJDs' -FillColor $colHeaderBg | Out-Null

    # ==================================================================
    # SHEET 2 - Level Config
    # ==================================================================
    $wsLevels = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wsJobs)
    $wsLevels.Name = 'Level Config'
    Set-SheetBaseFont -Sheet $wsLevels
    $levelInfo = Write-CsvToSheet -Sheet $wsLevels -CsvPath $csvLevels
    Format-HeaderRow -Sheet $wsLevels -ColCount $levelInfo.Cols
    $wsLevels.Columns.Item(1).ColumnWidth = 12
    $wsLevels.Columns.Item(2).ColumnWidth = 30
    $wsLevels.Columns.Item(3).ColumnWidth = 14
    $wsLevels.Range($wsLevels.Cells(2, 3), $wsLevels.Cells($levelInfo.Rows, 3)).HorizontalAlignment = $xlCenter
    Freeze-TopRow -Excel $excel -Sheet $wsLevels

    $note = $wsLevels.Cells($levelInfo.Rows + 2, 1)
    $note.Value2 = 'Change a number in "Categories" and the generated documents change with it. ' +
                   'Add a row to add a level. No code change is needed for either.'
    $note.Font.Italic = $true
    $note.Font.Color = $colMuted

    # ==================================================================
    # SHEET 3 - Settings
    # ==================================================================
    $wsSettings = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wsLevels)
    $wsSettings.Name = 'Settings'
    Set-SheetBaseFont -Sheet $wsSettings
    $settingsInfo = Write-CsvToSheet -Sheet $wsSettings -CsvPath $csvSettings
    Format-HeaderRow -Sheet $wsSettings -ColCount $settingsInfo.Cols
    $wsSettings.Columns.Item(1).ColumnWidth = 26
    $wsSettings.Columns.Item(2).ColumnWidth = 40
    $wsSettings.Columns.Item(3).ColumnWidth = 62
    $wsSettings.Range($wsSettings.Cells(2, 3), $wsSettings.Cells($settingsInfo.Rows, 3)).WrapText = $true
    $wsSettings.Range($wsSettings.Cells(2, 3), $wsSettings.Cells($settingsInfo.Rows, 3)).Font.Italic = $true

    # ==================================================================
    # SHEET 0 - Start Here
    # ==================================================================
    $wsStart = $wb.Worksheets.Add($wsJobs)
    $wsStart.Name = 'Start Here'
    Set-SheetBaseFont -Sheet $wsStart
    $wsStart.Columns.Item(1).ColumnWidth = 3
    $wsStart.Columns.Item(2).ColumnWidth = 104
    $wsStart.Cells.Font.Size = 10

    $startLines = @(
        @{ text = 'Excel-Driven Job Description Generator';           size = 18; bold = $true;  color = $colHeaderBg },
        @{ text = 'A demonstration workbook. All data in it is fictional.'; size = 10; bold = $false; color = $colMuted },
        @{ text = '';                                                  size = 10; bold = $false; color = $colInk },
        @{ text = 'How to generate a job description';                 size = 12; bold = $true;  color = $colAccent },
        @{ text = '1.  Open the "Job Descriptions" sheet and click anywhere in the row you want.'; size = 10; bold = $false; color = $colInk },
        @{ text = '2.  Press the green "Generate JD" button at the top left of that sheet.';       size = 10; bold = $false; color = $colInk },
        @{ text = '3.  The document appears in the folder named on the "Settings" sheet.';         size = 10; bold = $false; color = $colInk },
        @{ text = '';                                                  size = 10; bold = $false; color = $colInk },
        @{ text = 'How the document is shaped';                        size = 12; bold = $true;  color = $colAccent },
        @{ text = 'The "Level Config" sheet decides how many responsibility categories each job level gets.'; size = 10; bold = $false; color = $colInk },
        @{ text = 'The Word template decides what everything looks like, and how many category rows sit on the first page.'; size = 10; bold = $false; color = $colInk },
        @{ text = 'The "Settings" sheet decides where the template and the output folder are.';    size = 10; bold = $false; color = $colInk },
        @{ text = '';                                                  size = 10; bold = $false; color = $colInk },
        @{ text = 'If something goes wrong';                           size = 12; bold = $true;  color = $colAccent },
        @{ text = 'Every run writes a log to the folder named by "LogFolder" on the Settings sheet.'; size = 10; bold = $false; color = $colInk },
        @{ text = 'The message box at the end of a run lists any row it refused, and why.';        size = 10; bold = $false; color = $colInk }
    )
    for ($i = 0; $i -lt $startLines.Count; $i++) {
        $cell = $wsStart.Cells($i + 2, 2)
        $cell.Value2 = $startLines[$i].text
        $cell.Font.Size = $startLines[$i].size
        $cell.Font.Bold = $startLines[$i].bold
        $cell.Font.Color = $startLines[$i].color
    }

    $startBtnTop = $wsStart.Cells(20, 2).Top
    $startBtnLeft = $wsStart.Cells(20, 2).Left
    Add-MacroButton -Sheet $wsStart -Left $startBtnLeft -Top $startBtnTop -Width 230 -Height 34 `
        -Caption 'Generate ALL job descriptions' -Macro 'GenerateAllJDs' -FillColor $colAccent | Out-Null
    Add-MacroButton -Sheet $wsStart -Left ($startBtnLeft + 246) -Top $startBtnTop -Width 190 -Height 34 `
        -Caption 'Run the VBA unit tests' -Macro 'RunUnitTests' -FillColor $colHeaderBg | Out-Null

    $wsStart.Range('A1').Select() | Out-Null

    # ==================================================================
    # VBA
    # ==================================================================
    $vbProject = $wb.VBProject
    $sources = @()
    $sources += @(Get-ChildItem -Path (Join-Path $repoRoot 'src') -Filter *.bas -File | Sort-Object Name)
    $sources += @(Get-ChildItem -Path (Join-Path $repoRoot 'src') -Filter *.cls -File | Sort-Object Name)
    $unitTests = Join-Path $repoRoot 'tests\modUnitTests.bas'
    if (Test-Path $unitTests) { $sources += @(Get-Item $unitTests) }

    if ($sources.Count -eq 0) { throw "No VBA sources found under $repoRoot\src" }

    # LINE ENDINGS ARE PART OF THE FILE FORMAT.
    #
    # VBComponents.Import parses the header at the top of a .cls file
    # ("VERSION 1.0 CLASS / BEGIN ... END / Attribute VB_Name") to decide what
    # kind of component it is building. Given LF-only line endings it does not
    # recognise the header, silently imports the class as a STANDARD MODULE, and
    # the project then fails to compile on the first "New clsCategory" - at which
    # point Excel reports that no macros are available at all, which sends you
    # looking at macro security instead of at line endings.
    #
    # The repository stores these files with CRLF (see .gitattributes). This step
    # is the belt to that braces: whatever arrives, what gets imported is CRLF.
    $staging = Join-Path ([System.IO.Path]::GetTempPath()) ("jdvba_" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Force -Path $staging | Out-Null
    try {
        foreach ($f in $sources) {
            $text = [System.IO.File]::ReadAllText($f.FullName)
            $text = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
            $staged = Join-Path $staging $f.Name
            [System.IO.File]::WriteAllText($staged, $text, (New-Object System.Text.UTF8Encoding($false)))

            $component = $vbProject.VBComponents.Import($staged)
            $kind = switch ($component.Type) { 1 { 'module' } 2 { 'class' } default { "type $($component.Type)" } }

            # A .cls that did not arrive as a class module is a build failure, not
            # a curiosity: nothing downstream will compile.
            if ($f.Extension -eq '.cls' -and $component.Type -ne 2) {
                throw "$($f.Name) imported as $kind instead of a class module."
            }
            Write-Host ("  imported {0,-26} ({1})" -f $f.Name, $kind)
        }
    }
    finally {
        Remove-Item $staging -Recurse -Force -ErrorAction SilentlyContinue
    }

    # ==================================================================
    # SAVE
    # ==================================================================
    $outDir = Split-Path $OutputPath -Parent
    if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
    if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }

    $wb.SaveAs($OutputPath, $xlOpenXMLWorkbookMacroEnabled)
    $wb.Close($false)

    # Metadata is stamped on the CLOSED file, for the same reason as the
    # template: Excel rewrites docProps on its own save. Only docProps is
    # touched - vbaProject.bin and every worksheet part are copied verbatim.
    Set-OoxmlProperties -Path $OutputPath -Title 'Job Description Database' `
        -Subject $script:JdProjectName

    Write-Host "  jobs      : $($jobsInfo.Rows - 1) rows x $($jobsInfo.Cols) columns"
    Write-Host "  levels    : $($levelInfo.Rows - 1)"
    Write-Host "  settings  : $($settingsInfo.Rows - 1)"
    Write-Host "  modules   : $($sources.Count)"
    Write-Host "Workbook written: $OutputPath"
}
catch {
    throw ("Build-Workbook failed at line {0}: {1}`n  {2}" -f `
           $_.InvocationInfo.ScriptLineNumber, $_.Exception.Message, $_.InvocationInfo.Line.Trim())
}
finally {
    Close-OfficeSession -Session $session
}
