<#
.SYNOPSIS
    Builds templates/Demo_JD_Template.docx from scratch using Word automation.

.DESCRIPTION
    The template is the DESIGN of the job description: page geometry, styles,
    the banded section headings, the two-up responsibility grid, the profile and
    approval blocks, and the bookmarks the generator writes into. It is built by
    this script rather than hand-edited so that:

      * the repository's source of truth for the design is readable text, and a
        change to it shows up as a diff instead of as a new binary blob;
      * anyone cloning the repository can regenerate it;
      * the structural contract the VBA depends on - bookmark names, style
        names, the grid's shape - is stated in one place and verified before the
        file is written.

    LAYOUT
    ------
    The document follows the layout convention used for corporate job
    descriptions: a masthead across the top, a title-and-reporting-line
    block, two-up narrative panels, a numbered responsibility grid two categories
    to a row, a disclaimer closing that section, then a second page carrying the
    candidate profile, the employee consent and the approval signatures.

        +--------------------------------------------------+
        | HELVARA GROUP                            [emblem] |  masthead
        | JOB DESCRIPTION                                   |
        +--------------------------------------------------+
        | TITLE & REPORTING LINE                           |  section band
        | TITLE:      ...        JOB FAMILY: ...           |
        | DEPARTMENT: ...        JOB LEVEL:  ...           |
        | REPORTS TO: ...        LOCATION:   ...           |
        +------------------------+-------------------------+
        | ROLE PURPOSE           | ROLE SUMMARY            |  two-up panels
        +------------------------+-------------------------+
        | KEY RESPONSIBILITIES                             |  section band
        | 01 Category      |     | 02 Category             |  grid row 1
        | 03 Category      |     | 04 Category             |  grid row 2
        | disclaimer                                       |
        ---------------- page break ------------------------
        | QUALIFICATIONS         | EXPERIENCE              |
        | SKILLS AND KNOWLEDGE   | KEY COMPETENCIES        |
        | EMPLOYEE CONSENT                                 |
        | LINE MANAGER           | HEAD OF PEOPLE & CULTURE|
        |   Name / Sign / Date   |   Name / Sign / Date    |
        +--------------------------------------------------+

    The masthead is a TABLE AT THE TOP OF THE BODY, not a Word header. That is
    what makes it appear on page one and nowhere else, without depending on a
    "different first page" setting that a later edit could switch off.

    TYPOGRAPHY AND COLOUR
    ---------------------
    Calibri throughout, 8pt for body text and bullets, 8.5pt for panel headings
    and field values, 9pt for the section bands, 15pt for the company name. The
    document is deliberately dense: two columns of 8pt bullets, half-point cell
    padding, and paragraph spacing measured in one-and-a-half points. A job
    description that runs to six pages does not get read.

    One brand colour carries the section bands, with two tints of it behind the
    field labels and the two-up panels. The full palette is at the top of this
    script and nothing below invents a colour of its own.

    Everything here - company name, logo, colours, consent wording, signatory
    titles - is fictional and belongs to this repository.

.PARAMETER OutputPath
    Where to write the template. Defaults to templates/Demo_JD_Template.docx.

.PARAMETER Force
    Build even if a Word window is already open. See build/Common.ps1 for why
    that is dangerous.
#>
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'templates\Demo_JD_Template.docx'),
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path $PSScriptRoot -Parent
$logoPath = Join-Path $repoRoot 'templates\assets\demo_logo.png'

# ---------------------------------------------------------------- Word enums
$wdAlignParagraphLeft      = 0
$wdAlignParagraphCenter    = 1
$wdAlignParagraphRight     = 2
$wdLineStyleNone           = 0
$wdLineStyleSingle         = 1
$wdLineWidth050pt          = 4
$wdBorderTop               = -1
$wdBorderLeft              = -2
$wdBorderBottom            = -3
$wdBorderRight             = -4
$wdBorderHorizontal        = -5
$wdBorderVertical          = -6
$wdCollapseStart           = 1
$wdCellAlignVerticalTop    = 0
$wdCellAlignVerticalCenter = 1
$wdAutoFitFixed            = 0
$wdFieldEmpty              = -1
$wdFormatDocumentDefault   = 16
$wdDoNotSaveChanges        = 0
$wdTrailingTab             = 0
$wdWithinTable             = 12
$wdHeaderFooterPrimary     = 1
$wdHeaderFooterFirstPage   = 2
$wdListApplyToWholeList    = 0
$wdWord10ListBehavior      = 2
$wdRowHeightAtLeast        = 2

# ---------------------------------------------------------------- palette
#
# Word stores a colour as BGR packed into a Long, not as RGB - blue is the HIGH
# byte. Getting that backwards produces a document that is the right design in
# the wrong colours, which is a surprisingly hard bug to see.
function ConvertTo-WdColor([int]$r, [int]$g, [int]$b) { return ($b * 65536) + ($g * 256) + $r }

# A muted teal corporate palette: one strong colour for the section bands, two
# tints of it for the label and panel washes, and two near-blacks for text.
# Every value used anywhere in the document is here; nothing below invents one.
$colBrand      = ConvertTo-WdColor  47  90  99    # #2F5A63  bands, labels, company name
$colBrandLight = ConvertTo-WdColor  73 131 142    # #49838E  the "Job Description" line
$colLabelWash  = ConvertTo-WdColor 234 241 242    # #EAF1F2  behind field labels
$colPanelWash  = ConvertTo-WdColor 250 250 250    # #FAFAFA  behind the two-up panels
$colNoteWash   = ConvertTo-WdColor 242 242 242    # #F2F2F2  behind the disclaimer
$colHeadInk    = ConvertTo-WdColor   0  16  15    # #00100F  panel headings
$colBodyInk    = ConvertTo-WdColor  36  51  58    # #24333A  body text and bullets
$colWhite      = ConvertTo-WdColor 255 255 255
$colRule       = ConvertTo-WdColor   0   0   0    # #000000  hairline table grid
$colHairline   = ConvertTo-WdColor 176 190 197    # #B0BEC5  rules to sign on
$colMuted      = ConvertTo-WdColor 120 134 143    # #78868F  the page-number footer

# Calibri: the document is dense - 8pt bullets two columns to a page - and
# Calibri stays legible at that size in a way most alternatives do not.
$FONT = 'Calibri'

# ---------------------------------------------------------------- guard
. (Join-Path $PSScriptRoot 'Common.ps1')
Assert-OfficeFree -ProcessName WINWORD -Force:$Force

Write-Host 'Building the demo template...'

if (-not (Test-Path $logoPath)) {
    Write-Host '  logo missing - generating it'
    & (Join-Path $PSScriptRoot 'New-DemoLogo.ps1') | Out-Null
}

$session = New-OfficeSession -ProgId Word.Application
$word = $session.App

try {
    $doc = $word.Documents.Add()

    # =====================================================================
    # PAGE GEOMETRY
    #
    # Letter, with narrow margins. The two-up grid needs the width, and a job
    # description that runs to four pages because of generous margins is a
    # document nobody reads to the end.
    #
    # Everything below is expressed in POINTS rather than centimetres, because
    # the column widths have to add up to the usable width exactly. 540pt splits
    # into two 265pt panels and a 10pt gutter with nothing left over; the same
    # layout in millimetres accumulates rounding error and Word quietly widens
    # the last column to absorb it.
    # =====================================================================
    $ps = $doc.PageSetup
    $ps.PageWidth    = 612          # Letter, 8.5in
    $ps.PageHeight   = 792          #         11in
    $ps.TopMargin    = 31
    $ps.BottomMargin = 31
    $ps.LeftMargin   = 36
    $ps.RightMargin  = 36
    $ps.HeaderDistance = 18
    $ps.FooterDistance = 14

    $usableWidth = [math]::Round($ps.PageWidth - $ps.LeftMargin - $ps.RightMargin, 1)   # 540

    # The two-up geometry, quoted once and used everywhere below.
    $GUTTER = 10.0
    $PANEL  = [math]::Round(($usableWidth - $GUTTER) / 2, 1)                            # 265

    # Cell padding. The design is tight: half a point either side, nothing top or
    # bottom. Vertical rhythm comes from paragraph spacing, which is easier to
    # reason about than a mixture of the two.
    $PAD_X = 0.5

    # =====================================================================
    # STYLES
    #
    # Every visual decision lives here, so the generator can restrict itself to
    # assigning style NAMES. Changing the look of a job description is then an
    # edit to this script (or to the .docx in Word) and never a code change.
    # =====================================================================
    function New-JdStyle {
        param(
            [object]$Doc, [string]$Name, [double]$Size, [bool]$Bold = $false,
            [bool]$Italic = $false, [int]$Color = 0, [double]$SpaceBefore = 0,
            [double]$SpaceAfter = 0, [bool]$AllCaps = $false, [double]$LetterSpacing = 0,
            [double]$LeftIndent = 0, [double]$FirstLineIndent = 0,
            [double]$LineSpacing = 1.0, [int]$Alignment = 0, [int]$ShadingColor = -1
        )
        $st = $Doc.Styles.Add($Name, 1)          # wdStyleTypeParagraph
        $st.Font.Name = $FONT
        $st.Font.Size = $Size
        $st.Font.Bold = $Bold
        $st.Font.Italic = $Italic
        $st.Font.Color = $Color
        $st.Font.AllCaps = $AllCaps
        $st.Font.Spacing = $LetterSpacing
        $pf = $st.ParagraphFormat
        $pf.Alignment = $Alignment
        $pf.SpaceBefore = $SpaceBefore
        $pf.SpaceAfter = $SpaceAfter
        $pf.LineSpacingRule = 5                  # wdLineSpaceMultiple
        $pf.LineSpacing = 12 * $LineSpacing
        $pf.LeftIndent = $LeftIndent
        $pf.FirstLineIndent = $FirstLineIndent
        # Deliberately NOT set: KeepWithNext. Inside a table, a keep on any
        # paragraph welds the whole row to the row below it. Keeps are the
        # pagination engine's business, applied on measurement, never baked in.
        $pf.KeepWithNext = $false
        $pf.KeepTogether = $false
        $pf.WidowControl = $true
        if ($ShadingColor -ge 0) { $st.Shading.BackgroundPatternColor = $ShadingColor }
        return $st
    }

    # Normal underpins the spacer cells and anything not styled explicitly.
    $normal = $doc.Styles.Item('Normal')
    $normal.Font.Name = $FONT
    $normal.Font.Size = 8
    $normal.Font.Color = $colBodyInk
    $normal.ParagraphFormat.SpaceAfter = 0
    $normal.ParagraphFormat.SpaceBefore = 0
    $normal.ParagraphFormat.LineSpacingRule = 5
    $normal.ParagraphFormat.LineSpacing = 12

    # --- the two heading levels ------------------------------------------
    #
    # BAND: white on the brand colour, centred, spanning the full width of
    # whatever it sits in. Reserved for the structural divisions of the
    # document - Title & Reporting Line, Key Responsibilities, Employee
    # Consent, and each signatory block.
    #
    # PANEL HEADING: bold near-black on the panel wash. Used inside the two-up
    # panels - Role Purpose, each numbered category, Qualifications and the
    # rest. Keeping the two levels visually distinct is what stops the page
    # turning into a wall of teal bars.
    New-JdStyle -Doc $doc -Name 'JD Band' -Size 9 -Bold $true -Color $colWhite `
        -Alignment $wdAlignParagraphCenter -SpaceBefore 1.5 -SpaceAfter 1.5 `
        -ShadingColor $colBrand | Out-Null

    # The band's twin, without the paragraph shading: used where the CELL is
    # shaded instead, so a heading can span a merged cell and still read as one
    # continuous bar.
    New-JdStyle -Doc $doc -Name 'JD Band Plain' -Size 8 -Bold $true -Color $colWhite `
        -Alignment $wdAlignParagraphCenter -SpaceBefore 1 -SpaceAfter 1 | Out-Null

    New-JdStyle -Doc $doc -Name 'JD Panel Heading' -Size 8.5 -Bold $true -Color $colHeadInk `
        -SpaceAfter 2 | Out-Null

    # Structurally distinct from JD Panel Heading, visually identical to it.
    # This one is the MARKER the category engine looks for when it asks a row
    # which of its cells are category slots, so it must never be applied to
    # anything that is not a slot.
    New-JdStyle -Doc $doc -Name 'JD Category Heading' -Size 8.5 -Bold $true -Color $colHeadInk `
        -SpaceAfter 2 | Out-Null

    # --- the brand line ---------------------------------------------------
    New-JdStyle -Doc $doc -Name 'JD Brand' -Size 15 -Bold $true -Color $colBrand `
        -SpaceAfter 0.5 | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Brand Sub' -Size 11 -Color $colBrandLight | Out-Null

    # --- body text --------------------------------------------------------
    New-JdStyle -Doc $doc -Name 'JD Body' -Size 8 -Color $colBodyInk -SpaceAfter 1.5 | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Field Label' -Size 8 -Bold $true -Color $colBrand | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Field Value' -Size 8.5 -Color $colBodyInk | Out-Null

    # Bullets sit 13pt in with a 10pt hanging indent, so the glyph is at 3pt and
    # the text lines up at 13pt. Those three numbers also appear on the list
    # level below; they have to agree, or the first line of a bullet starts in a
    # different place from the ones that wrap.
    New-JdStyle -Doc $doc -Name 'JD Bullet' -Size 8 -Color $colBodyInk `
        -SpaceAfter 1.5 -LeftIndent 13 -FirstLineIndent -10 | Out-Null

    # The disclaimer is a full-width note under the responsibilities, centred on
    # its own wash. Not italic and not smaller than the body: it is a legal
    # statement people are meant to read.
    New-JdStyle -Doc $doc -Name 'JD Disclaimer' -Size 8 -Color $colBodyInk `
        -Alignment $wdAlignParagraphCenter -SpaceBefore 1.5 -SpaceAfter 1.5 `
        -ShadingColor $colNoteWash | Out-Null

    New-JdStyle -Doc $doc -Name 'JD Consent' -Size 8 -Color $colBodyInk -SpaceAfter 1.5 | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Signature Label' -Size 8 -Bold $true -Color $colBrand | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Signature Line' -Size 8.5 -Color $colBodyInk | Out-Null

    # The separator that keeps two consecutive tables from welding into one.
    # At body size it doubles as the gap between sections, which is where the
    # document's vertical rhythm comes from.
    New-JdStyle -Doc $doc -Name 'JD Table Gap' -Size 8 -Color $colBodyInk | Out-Null

    # -----------------------------------------------------------------
    # THE BULLET LIST TEMPLATE, LINKED TO THE STYLE
    #
    # ListLevel.LinkedStyle ties a list level to a paragraph style. Once that
    # link exists, assigning the style "JD Bullet" to a paragraph gives it the
    # bullet glyph, the indent and the tab stop - which is why the generator
    # never has to know what a bullet looks like.
    # -----------------------------------------------------------------
    $lt = $doc.ListTemplates.Add($false)          # $false = not outline-numbered
    $lvl = $lt.ListLevels.Item(1)
    # NumberStyle is deliberately NOT assigned. On a list template created by
    # ListTemplates.Add, Word rejects the write with a bare HRESULT (0x800A1200)
    # - it derives the style from the format instead. Setting NumberFormat to a
    # Symbol-font character is what makes this a bullet list, and the probe near
    # the end of this script verifies that it worked rather than assuming it.
    #
    # Note the explicit [string] cast. A PowerShell [char] handed to a COM
    # property arrives as its numeric VARIANT, and the bullet then renders as the
    # literal text "183" on every line of every document.
    $lvl.NumberFormat = [string][char]0x2022      # U+2022 BULLET, drawn by Calibri itself
    $lvl.Font.Name = $FONT
    $lvl.Font.Size = 8
    $lvl.Font.Color = $colBodyInk
    $lvl.TrailingCharacter = $wdTrailingTab
    # These three must agree with the indents on the JD Bullet style above:
    # glyph at 3pt, text at 13pt, tab stop at 13pt.
    $lvl.NumberPosition = 3
    $lvl.TextPosition = 13
    $lvl.TabPosition = 13
    $lvl.LinkedStyle = 'JD Bullet'

    # =====================================================================
    # BUILDING HELPERS
    # =====================================================================
    function Get-TailParagraph {
        param([object]$Doc)
        $p = $Doc.Paragraphs.Item($Doc.Paragraphs.Count)
        $txt = ($p.Range.Text -replace "[\r\a\f\t]", '').Trim()
        if ($p.Range.Information($wdWithinTable) -or $txt.Length -gt 0) {
            $Doc.Content.InsertParagraphAfter()
            $p = $Doc.Paragraphs.Item($Doc.Paragraphs.Count)
        }
        return $p
    }

    function Add-JdParagraph {
        param([object]$Doc, [string]$Text, [string]$StyleName)
        $p = Get-TailParagraph -Doc $Doc
        if ($Text) { $p.Range.InsertBefore($Text) }
        $p.Range.Style = $Doc.Styles.Item($StyleName)
        return $p
    }

    # A bookmark must cover the text INSIDE a paragraph and never its paragraph
    # mark - overwriting a bookmark that owns its mark merges two paragraphs.
    function Add-JdBookmark {
        param([object]$Doc, [object]$Paragraph, [string]$Name)
        $r = $Paragraph.Range.Duplicate
        $r.SetRange($Paragraph.Range.Start, $Paragraph.Range.End - 1)
        $Doc.Bookmarks.Add($Name, $r) | Out-Null
    }

    # TWO ADJACENT TABLES ARE ONE TABLE.
    #
    # If a table is inserted at a point that directly follows another table,
    # with no paragraph between them, Word does not create a second table - it
    # WELDS the new rows onto the existing one. Nothing fails, nothing warns; the
    # next Table.Cell(1, 4) simply addresses a cell that belonged to the previous
    # table's first row, and the error surfaces hundreds of lines later as "the
    # requested member of the collection does not exist".
    #
    # A four-point empty paragraph between them keeps them apart. It is invisible
    # in the rendered page and it is what makes "the grid table" a thing that
    # exists at all - without it the grid would be welded to whatever precedes it
    # and the generator's row arithmetic would be meaningless.
    function Add-JdTable {
        param([object]$Doc, [int]$Rows, [int]$Cols)
        $p = Get-TailParagraph -Doc $Doc

        $n = $Doc.Paragraphs.Count
        if ($n -ge 2 -and $Doc.Paragraphs.Item($n - 1).Range.Information($wdWithinTable)) {
            $p.Range.Style = $Doc.Styles.Item('JD Table Gap')
            $Doc.Content.InsertParagraphAfter()
            $p = $Doc.Paragraphs.Item($Doc.Paragraphs.Count)
        }

        $r = $p.Range.Duplicate
        $r.Collapse($wdCollapseStart)
        $tbl = $Doc.Tables.Add($r, $Rows, $Cols)
        $tbl.AutoFitBehavior($wdAutoFitFixed)
        $tbl.Range.Cells.VerticalAlignment = $wdCellAlignVerticalTop
        foreach ($b in @($wdBorderTop, $wdBorderLeft, $wdBorderBottom, $wdBorderRight,
                         $wdBorderHorizontal, $wdBorderVertical)) {
            $tbl.Borders.Item($b).LineStyle = $wdLineStyleNone
        }
        return $tbl
    }

    # Draw one of a table's six borders as a hairline.
    #
    # LineWidth is refused ("one of the values passed is out of range") for a
    # border that does not exist on this particular table - insideH on a
    # single-row table, insideV on a single-column one. LineStyle on the same
    # border is accepted silently. Rather than making every caller work out
    # which of the six borders its table actually has, the width and colour are
    # applied defensively: a border that is not there needs no width.
    function Set-TableRule {
        param([object]$Table, [int]$Which, [int]$Color)
        $border = $Table.Borders.Item($Which)
        $border.LineStyle = $wdLineStyleSingle
        try {
            $border.LineWidth = $wdLineWidth050pt
            $border.Color = $Color
        }
        catch {
            Write-Verbose "Border $Which is not applicable to this table; width left alone."
        }
    }

    # Widths are assigned CELL BY CELL rather than through Columns.Item(n).Width.
    # Word refuses the column-level assignment on any table whose rows do not all
    # share a width ("Cannot access individual columns in this collection because
    # the table has mixed cell widths"), which includes every table that has, or
    # will have, a merged cell. Setting each cell's preferred width in points is
    # unconditional, and it is what actually survives a merge.
    function Set-ColumnWidths {
        param([object]$Table, [double[]]$Widths)
        $wdPreferredWidthPoints = 3
        $Table.PreferredWidthType = $wdPreferredWidthPoints
        $Table.PreferredWidth = ($Widths | Measure-Object -Sum).Sum
        $rowCount = $Table.Rows.Count
        for ($r = 1; $r -le $rowCount; $r++) {
            # Address the row's own cells rather than Cell(r, n): after a merge a
            # row has fewer cells than the table has columns, and Cell(r, n) then
            # raises "the requested member of the collection does not exist".
            $cells = $Table.Rows.Item($r).Cells
            $n = [math]::Min($cells.Count, $Widths.Count)
            for ($i = 1; $i -le $n; $i++) {
                $cell = $cells.Item($i)
                $cell.PreferredWidthType = $wdPreferredWidthPoints
                $cell.PreferredWidth = $Widths[$i - 1]
            }
        }
    }

    function Set-CellPadding {
        param([object]$Table, [double]$Top, [double]$Bottom, [double]$Left, [double]$Right)
        $Table.TopPadding = $Top
        $Table.BottomPadding = $Bottom
        $Table.LeftPadding = $Left
        $Table.RightPadding = $Right
    }

    # The cell's content range, WITHOUT the end-of-cell marker. Every cell write
    # in this script goes through here for the reason set out in the VBA's
    # modBookmarkMapper: the marker cannot be deleted, and including it in an
    # assignment either fails or damages the cell.
    function Get-CellContentRange {
        param([object]$Cell)
        $r = $Cell.Range.Duplicate
        $r.SetRange($Cell.Range.Start, $Cell.Range.End - 1)
        return $r
    }

    function Set-CellParagraphs {
        param([object]$Doc, [object]$Cell, [string[]]$Texts, [string[]]$StyleNames)
        $r = Get-CellContentRange -Cell $Cell
        $r.Text = ($Texts -join [char]13)
        $r = Get-CellContentRange -Cell $Cell
        $count = $r.Paragraphs.Count
        for ($i = 1; $i -le $count; $i++) {
            $name = if ($i -le $StyleNames.Count) { $StyleNames[$i - 1] } else { $StyleNames[-1] }
            $r.Paragraphs.Item($i).Range.Style = $Doc.Styles.Item($name)
        }
    }

    function Add-CellBookmark {
        param([object]$Doc, [object]$Cell, [int]$ParagraphIndex, [string]$Name)
        $r = Get-CellContentRange -Cell $Cell
        $p = $r.Paragraphs.Item($ParagraphIndex)
        $b = $p.Range.Duplicate
        $b.SetRange($p.Range.Start, $p.Range.End - 1)
        $Doc.Bookmarks.Add($Name, $b) | Out-Null
    }

    # A two-up panel: a bold heading on the panel wash, then the content
    # paragraph the generator fills. Used for role purpose / summary and for all
    # four profile blocks.
    function Set-PanelCell {
        param([object]$Doc, [object]$Cell, [string]$Heading, [string]$Placeholder,
              [string]$BodyStyle, [string]$Bookmark, [int]$Wash = -1)
        Set-CellParagraphs -Doc $Doc -Cell $Cell -Texts @($Heading, $Placeholder) `
                           -StyleNames @('JD Panel Heading', $BodyStyle)
        if ($Wash -ge 0) { $Cell.Shading.BackgroundPatternColor = $Wash }
        Add-CellBookmark -Doc $Doc -Cell $Cell -ParagraphIndex 2 -Name $Bookmark
    }

    # =====================================================================
    # BODY 1 - the masthead
    #
    # A table at the top of the BODY, not a Word header. Page one carries the
    # brand; every later page starts straight into content. The requirement
    # "logo on page one only" is therefore satisfied by where the masthead
    # lives, not by a "different first page" setting that a later edit could
    # switch off.
    #
    # Company name and strapline on the left, logo right-aligned opposite.
    # =====================================================================
    $tblBrand = Add-JdTable -Doc $doc -Rows 1 -Cols 2
    $wBrandText = 340.0
    Set-ColumnWidths -Table $tblBrand -Widths @($wBrandText, ($usableWidth - $wBrandText))
    Set-CellPadding -Table $tblBrand -Top 0 -Bottom 0 -Left $PAD_X -Right $PAD_X
    $tblBrand.Range.Cells.VerticalAlignment = $wdCellAlignVerticalCenter

    Set-CellParagraphs -Doc $doc -Cell $tblBrand.Cell(1, 1) `
        -Texts @('HELVARA GROUP', 'JOB DESCRIPTION') `
        -StyleNames @('JD Brand', 'JD Brand Sub')

    $logoRange = Get-CellContentRange -Cell $tblBrand.Cell(1, 2)
    $logoRange.ParagraphFormat.Alignment = $wdAlignParagraphRight
    $shape = $logoRange.InlineShapes.AddPicture($logoPath, $false, $true, $logoRange)
    $shape.LockAspectRatio = -1
    # Assigning InlineShape.Height directly is rejected here ("Command failed");
    # Word wants the change expressed as a percentage of the picture's natural
    # size. Scaling both axes by the same factor keeps the aspect ratio.
    $logoScale = (46.5 / $shape.Height) * 100.0
    $shape.ScaleHeight = $logoScale
    $shape.ScaleWidth  = $logoScale

    # =====================================================================
    # BODY 2 - title and reporting line
    #
    # Labels sit on their own pale wash, values on white. Two label/value pairs
    # per row, identity down the left and classification down the right.
    # =====================================================================
    Add-JdParagraph -Doc $doc -Text 'Title & Reporting Line' -StyleName 'JD Band' | Out-Null

    $tblId = Add-JdTable -Doc $doc -Rows 3 -Cols 4
    $wIdLabel = 75.0
    $wIdValue = [math]::Round(($usableWidth / 2) - $wIdLabel, 2)          # 195
    Set-ColumnWidths -Table $tblId -Widths @(
        $wIdLabel, $wIdValue, $wIdLabel, ($usableWidth - (2 * $wIdLabel) - $wIdValue))
    Set-CellPadding -Table $tblId -Top 1 -Bottom 1 -Left $PAD_X -Right $PAD_X
    $tblId.Range.Cells.VerticalAlignment = $wdCellAlignVerticalCenter

    # Field order follows the layout convention: identity down the left,
    # classification and reporting down the right.
    $identity = @(
        @{ r = 1; c = 1; label = 'Title:';       bm = 'bmTitle';      ph = '<Job Title>' },
        @{ r = 1; c = 3; label = 'Job Family:';  bm = 'bmJobFamily';  ph = '<Job Family>' },
        @{ r = 2; c = 1; label = 'Department:';  bm = 'bmDepartment'; ph = '<Department>' },
        @{ r = 2; c = 3; label = 'Job Level:';   bm = 'bmJobLevel';   ph = '<Level>' },
        @{ r = 3; c = 1; label = 'Reports To:';  bm = 'bmReportsTo';  ph = '<Reports To>' },
        @{ r = 3; c = 3; label = 'Location:';    bm = 'bmLocation';   ph = '<Location>' }
    )
    foreach ($f in $identity) {
        $labelCell = $tblId.Cell($f.r, $f.c)
        Set-CellParagraphs -Doc $doc -Cell $labelCell -Texts @($f.label) `
                           -StyleNames @('JD Field Label')
        $labelCell.Shading.BackgroundPatternColor = $colLabelWash

        $valueCell = $tblId.Cell($f.r, $f.c + 1)
        Set-CellParagraphs -Doc $doc -Cell $valueCell -Texts @($f.ph) -StyleNames @('JD Field Value')
        Add-CellBookmark -Doc $doc -Cell $valueCell -ParagraphIndex 1 -Name $f.bm
    }

    # =====================================================================
    # BODY 3 - role purpose / role summary, two-up
    # =====================================================================
    $tblRole = Add-JdTable -Doc $doc -Rows 1 -Cols 3
    Set-ColumnWidths -Table $tblRole -Widths @($PANEL, $GUTTER, $PANEL)
    Set-CellPadding -Table $tblRole -Top 2 -Bottom 3 -Left $PAD_X -Right $PAD_X

    Set-PanelCell -Doc $doc -Cell $tblRole.Cell(1, 1) -Heading 'Role Purpose' `
        -Placeholder '<Role Purpose>' -BodyStyle 'JD Body' -Bookmark 'bmRolePurpose' `
        -Wash $colPanelWash
    Set-PanelCell -Doc $doc -Cell $tblRole.Cell(1, 3) -Heading 'Role Summary' `
        -Placeholder '<Role Summary>' -BodyStyle 'JD Body' -Bookmark 'bmRoleSummary' `
        -Wash $colPanelWash
    Set-CellParagraphs -Doc $doc -Cell $tblRole.Cell(1, 2) -Texts @('') -StyleNames @('Normal')

    # =====================================================================
    # BODY 4 - the responsibility grid
    #
    # Two rows of [ slot | spacer | slot ]. Those two rows are the ANCHOR BLOCK:
    # the number of rows the design ships is what the pagination engine reads off
    # the document to decide what belongs on the first responsibilities page.
    # Change $GRID_ROWS and the engine follows, with no code change anywhere.
    #
    # The grid is ONE table containing only slot rows. That is a deliberate
    # simplification over the arrangement where the first row and the rest live
    # in separate tables: it means "the slot rows" is exactly "the rows of this
    # table", and the engine never has to walk across a table boundary to decide
    # what is a category and what is not.
    # =====================================================================
    Add-JdParagraph -Doc $doc -Text 'Key Responsibilities' -StyleName 'JD Band' | Out-Null

    $GRID_ROWS = 2
    $tblGrid = Add-JdTable -Doc $doc -Rows $GRID_ROWS -Cols 3
    Set-ColumnWidths -Table $tblGrid -Widths @($PANEL, $GUTTER, $PANEL)
    Set-CellPadding -Table $tblGrid -Top 2 -Bottom 3 -Left $PAD_X -Right $PAD_X

    for ($r = 1; $r -le $GRID_ROWS; $r++) {
        foreach ($c in @(1, 3)) {
            Set-CellParagraphs -Doc $doc -Cell $tblGrid.Cell($r, $c) `
                -Texts @('<Category>', '<Responsibility>') `
                -StyleNames @('JD Category Heading', 'JD Bullet')
            $tblGrid.Cell($r, $c).Shading.BackgroundPatternColor = $colPanelWash
        }
        # The spacer cell keeps a single Normal paragraph. That is what
        # distinguishes it from a slot: SlotCellIndices looks for the category
        # heading style, not for a cell number and not for a width.
        Set-CellParagraphs -Doc $doc -Cell $tblGrid.Cell($r, 2) -Texts @('') -StyleNames @('Normal')
    }

    # The bookmark that lets the generator find the grid at all.
    Add-CellBookmark -Doc $doc -Cell $tblGrid.Cell(1, 1) -ParagraphIndex 1 -Name 'bmCategoryGrid'

    # --- disclaimer, closing the responsibilities section --------------------
    $p = Add-JdParagraph -Doc $doc -Text '<Disclaimer>' -StyleName 'JD Disclaimer'
    Add-JdBookmark -Doc $doc -Paragraph $p -Name 'bmDisclaimer'

    # =====================================================================
    # BODY 5 - candidate profile, opening on a page of its own
    # =====================================================================
    $tblProfileA = Add-JdTable -Doc $doc -Rows 1 -Cols 3
    Set-ColumnWidths -Table $tblProfileA -Widths @($PANEL, $GUTTER, $PANEL)
    Set-CellPadding -Table $tblProfileA -Top 2 -Bottom 3 -Left $PAD_X -Right $PAD_X
    Set-PanelCell -Doc $doc -Cell $tblProfileA.Cell(1, 1) -Heading 'Qualifications' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmQualifications' `
        -Wash $colPanelWash
    Set-PanelCell -Doc $doc -Cell $tblProfileA.Cell(1, 3) -Heading 'Experience' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmExperience' `
        -Wash $colPanelWash
    Set-CellParagraphs -Doc $doc -Cell $tblProfileA.Cell(1, 2) -Texts @('') -StyleNames @('Normal')

    # The profile is a distinct logical section, so it opens a page. The break is
    # carried by the first paragraph INSIDE the first profile cell rather than by
    # an empty paragraph before the table: an empty paragraph would print as a
    # blank line at the top of page two, and would be one more thing for the
    # blank-page sweep to reason about.
    #
    # This break belongs to the TEMPLATE. The pagination engine will report a
    # blank page caused by it and will not remove it - the tool does not overrule
    # the designer.
    $tblProfileA.Cell(1, 1).Range.Paragraphs.Item(1).Range.ParagraphFormat.PageBreakBefore = $true

    $tblProfileB = Add-JdTable -Doc $doc -Rows 1 -Cols 3
    Set-ColumnWidths -Table $tblProfileB -Widths @($PANEL, $GUTTER, $PANEL)
    Set-CellPadding -Table $tblProfileB -Top 2 -Bottom 3 -Left $PAD_X -Right $PAD_X
    Set-PanelCell -Doc $doc -Cell $tblProfileB.Cell(1, 1) -Heading 'Skills and Knowledge' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmSkillsKnowledge' `
        -Wash $colPanelWash
    Set-PanelCell -Doc $doc -Cell $tblProfileB.Cell(1, 3) -Heading 'Key Competencies' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmKeyCompetencies' `
        -Wash $colPanelWash
    Set-CellParagraphs -Doc $doc -Cell $tblProfileB.Cell(1, 2) -Texts @('') -StyleNames @('Normal')

    # =====================================================================
    # BODY 6 - employee consent
    # =====================================================================
    Add-JdParagraph -Doc $doc -Text 'Employee Consent' -StyleName 'JD Band' | Out-Null

    # Hairline ruled, unlike the panels above: this is a form to be filled in by
    # hand, and the cell boundaries are where the pen goes.
    $tblConsent = Add-JdTable -Doc $doc -Rows 1 -Cols 2
    $wConsentText = 265.25
    Set-ColumnWidths -Table $tblConsent -Widths @($wConsentText, ($usableWidth - $wConsentText))
    Set-CellPadding -Table $tblConsent -Top 3 -Bottom 3 -Left 3 -Right 3
    foreach ($b in @($wdBorderTop, $wdBorderLeft, $wdBorderBottom, $wdBorderRight,
                     $wdBorderHorizontal, $wdBorderVertical)) {
        Set-TableRule -Table $tblConsent -Which $b -Color $colRule
    }

    $consentText = 'I confirm that I have read this job description and that its content has been ' +
                   'discussed with me. I accept the accountabilities set out in it. I understand ' +
                   'that the document describes the role rather than an exhaustive list of duties, ' +
                   'that it may be reviewed and varied after consultation with me, and that it ' +
                   'does not form part of my contract of employment.'
    Set-CellParagraphs -Doc $doc -Cell $tblConsent.Cell(1, 1) -Texts @($consentText) `
                       -StyleNames @('JD Consent')
    Add-CellBookmark -Doc $doc -Cell $tblConsent.Cell(1, 1) -ParagraphIndex 1 -Name 'bmEmployeeConsent'

    # The ruled lines carry a single space rather than nothing at all. Assigning
    # text that ENDS in a carriage return to a cell range does not produce the
    # trailing empty paragraph you would expect - Word absorbs it into the
    # end-of-cell marker - and the paragraph indices below would then be short.
    Set-CellParagraphs -Doc $doc -Cell $tblConsent.Cell(1, 2) `
        -Texts @('Employee name', ' ', 'Signature', ' ', 'Date', ' ') `
        -StyleNames @('JD Signature Label', 'JD Signature Line', 'JD Signature Label',
                      'JD Signature Line', 'JD Signature Label', 'JD Signature Line')
    # Ruled lines to sign on: a bottom border on the blank paragraphs.
    foreach ($i in @(2, 4, 6)) {
        $sp = (Get-CellContentRange -Cell $tblConsent.Cell(1, 2)).Paragraphs.Item($i)
        $sp.Range.ParagraphFormat.SpaceBefore = 9
        $sp.Range.ParagraphFormat.SpaceAfter = 4
        $sp.Range.ParagraphFormat.Borders.Item($wdBorderBottom).LineStyle = $wdLineStyleSingle
        $sp.Range.ParagraphFormat.Borders.Item($wdBorderBottom).LineWidth = $wdLineWidth050pt
        $sp.Range.ParagraphFormat.Borders.Item($wdBorderBottom).Color = $colHairline
    }

    # =====================================================================
    # BODY 7 - approval, two signatory blocks side by side
    # =====================================================================
    # Five columns: label, value, gutter, label, value. The two signatory blocks
    # therefore sit side by side with the same 10pt gutter as every other two-up
    # element on the page.
    #
    # Row one carries the two heading bands, each spanning its whole half of the
    # table. That needs a merge, and a merge changes how the table can be
    # addressed: from then on Table.Cell(row, column) refers to the table's
    # notional GRID rather than to what is actually there, and raises "the
    # requested member of the collection does not exist" for a cell plainly
    # visible on the page. Two rules make it safe:
    #   * set every width BEFORE merging, so the merged cell inherits the sum;
    #   * address cells as Rows.Item(r).Cells.Item(n) afterwards, which is
    #     positional and always agrees with the page.
    $wSignLabel = 75.0
    $wSignValue = [math]::Round($PANEL - $wSignLabel, 2)
    $tblSign = Add-JdTable -Doc $doc -Rows 4 -Cols 5
    Set-ColumnWidths -Table $tblSign -Widths @(
        $wSignLabel, $wSignValue, $GUTTER, $wSignLabel, $wSignValue)
    Set-CellPadding -Table $tblSign -Top 2 -Bottom 2 -Left 3 -Right 3
    $tblSign.Range.Cells.VerticalAlignment = $wdCellAlignVerticalCenter
    foreach ($b in @($wdBorderTop, $wdBorderLeft, $wdBorderBottom, $wdBorderRight,
                     $wdBorderHorizontal, $wdBorderVertical)) {
        Set-TableRule -Table $tblSign -Which $b -Color $colRule
    }

    Write-Verbose ("approval table: rows={0} cols={1} row1cells={2}" -f `
        $tblSign.Rows.Count, $tblSign.Columns.Count, $tblSign.Rows.Item(1).Cells.Count)

    # Merge [label|value] on each side of the gutter into one full-width band.
    # The row is re-fetched between merges: the first merge invalidates the cell
    # collection the second one would otherwise be indexing into.
    $tblSign.Rows.Item(1).Cells.Item(1).Merge($tblSign.Rows.Item(1).Cells.Item(2))
    $tblSign.Rows.Item(1).Cells.Item(3).Merge($tblSign.Rows.Item(1).Cells.Item(4))

    # A merge makes Word recompute the whole table's column geometry, and the
    # unmerged rows come out of it with widths that no longer line up - the
    # signature rules under Name, Signature and Date end at three different
    # places. Re-asserting every width AFTER the merge is what keeps the block
    # square: the merged row in its own three-cell shape, the rest in five.
    $signWidths = @($wSignLabel, $wSignValue, $GUTTER, $wSignLabel, $wSignValue)
    foreach ($pair in @(@(1, $PANEL), @(2, $GUTTER), @(3, $PANEL))) {
        $c = $tblSign.Rows.Item(1).Cells.Item($pair[0])
        $c.PreferredWidthType = 3          # wdPreferredWidthPoints
        $c.PreferredWidth = $pair[1]
    }
    for ($r = 2; $r -le $tblSign.Rows.Count; $r++) {
        $cells = $tblSign.Rows.Item($r).Cells
        for ($i = 1; $i -le $signWidths.Count; $i++) {
            $cells.Item($i).PreferredWidthType = 3
            $cells.Item($i).PreferredWidth = $signWidths[$i - 1]
        }
    }

    $bandCells = @(
        @{ index = 1; caption = 'Line Manager' },
        @{ index = 3; caption = 'Head of People & Culture' }
    )
    foreach ($block in $bandCells) {
        $bandCell = $tblSign.Rows.Item(1).Cells.Item($block.index)
        Set-CellParagraphs -Doc $doc -Cell $bandCell -Texts @($block.caption) `
                           -StyleNames @('JD Band Plain')
        $bandCell.Shading.BackgroundPatternColor = $colBrand
    }
    $bandGutter = $tblSign.Rows.Item(1).Cells.Item(2)
    Set-CellParagraphs -Doc $doc -Cell $bandGutter -Texts @('') -StyleNames @('Normal')
    foreach ($b in @($wdBorderTop, $wdBorderLeft, $wdBorderBottom, $wdBorderRight)) {
        $bandGutter.Borders.Item($b).LineStyle = $wdLineStyleNone
    }

    # Rows 2..4 are untouched by the merge and still have all five cells.
    $signRows = @('Name', 'Signature', 'Date')
    for ($i = 0; $i -lt $signRows.Count; $i++) {
        $row = $i + 2
        foreach ($labelCellIndex in @(1, 4)) {
            $cells = $tblSign.Rows.Item($row).Cells
            $labelCell = $cells.Item($labelCellIndex)
            Set-CellParagraphs -Doc $doc -Cell $labelCell `
                               -Texts @($signRows[$i]) -StyleNames @('JD Signature Label')
            $labelCell.Shading.BackgroundPatternColor = $colLabelWash

            $valueCell = $cells.Item($labelCellIndex + 1)
            Set-CellParagraphs -Doc $doc -Cell $valueCell -Texts @('') -StyleNames @('JD Signature Line')
        }
        # The gutter column has no grid: it is white space between two blocks,
        # not a cell of either of them.
        $gutterCell = $tblSign.Rows.Item($row).Cells.Item(3)
        Set-CellParagraphs -Doc $doc -Cell $gutterCell -Texts @('') -StyleNames @('Normal')
        foreach ($b in @($wdBorderTop, $wdBorderLeft, $wdBorderBottom, $wdBorderRight)) {
            $gutterCell.Borders.Item($b).LineStyle = $wdLineStyleNone
        }
        $tblSign.Rows.Item($row).Height = 22
        $tblSign.Rows.Item($row).HeightRule = $wdRowHeightAtLeast
    }

    # =====================================================================
    # FOOTER - page numbers on every page, nothing else
    #
    # The brand lives in the body, so the header stories stay empty and nothing
    # branded can leak onto page two.
    # =====================================================================
    $sec = $doc.Sections.Item(1)
    $ps.DifferentFirstPageHeaderFooter = $false
    $sec.Headers.Item($wdHeaderFooterPrimary).Range.Text = ''

    function Set-JdFooter {
        param([object]$Doc, [object]$Footer)
        # "Page  of " is laid down first, then the two fields are inserted from
        # RIGHT to LEFT so that the earlier offset is still valid when it is used.
        $Footer.Range.Text = 'Page  of '
        $start = $Footer.Range.Start

        $r = $Footer.Range.Duplicate
        $r.SetRange($start + 9, $start + 9)
        $Doc.Fields.Add($r, $wdFieldEmpty, 'NUMPAGES', $true) | Out-Null

        $r = $Footer.Range.Duplicate
        $r.SetRange($start + 5, $start + 5)
        $Doc.Fields.Add($r, $wdFieldEmpty, 'PAGE', $true) | Out-Null

        $Footer.Range.Font.Name = $FONT
        $Footer.Range.Font.Size = 7.5
        $Footer.Range.Font.Color = $colMuted
        $Footer.Range.ParagraphFormat.Alignment = $wdAlignParagraphCenter
    }
    Set-JdFooter -Doc $doc -Footer $sec.Footers.Item($wdHeaderFooterPrimary)

    # =====================================================================
    # VERIFY BEFORE WRITING
    #
    # The generator depends on this file's structure. Checking the contract here
    # turns "the JD came out with no bullets" into "Build-Template failed and
    # said which piece is missing".
    # =====================================================================
    $requiredBookmarks = @('bmTitle', 'bmDepartment', 'bmJobFamily', 'bmJobLevel', 'bmReportsTo',
                           'bmLocation', 'bmRolePurpose', 'bmRoleSummary', 'bmCategoryGrid',
                           'bmDisclaimer', 'bmQualifications', 'bmExperience', 'bmSkillsKnowledge',
                           'bmKeyCompetencies', 'bmEmployeeConsent')
    $missing = @($requiredBookmarks | Where-Object { -not $doc.Bookmarks.Exists($_) })
    if ($missing.Count -gt 0) { throw "Template build produced no bookmark(s): $($missing -join ', ')" }

    $requiredStyles = @('JD Band', 'JD Band Plain', 'JD Brand', 'JD Brand Sub', 'JD Body',
                        'JD Field Label', 'JD Field Value', 'JD Panel Heading',
                        'JD Category Heading', 'JD Bullet', 'JD Disclaimer', 'JD Consent',
                        'JD Signature Label', 'JD Signature Line', 'JD Table Gap')
    foreach ($s in $requiredStyles) { $null = $doc.Styles.Item($s) }   # throws if absent

    # Is the bullet style genuinely producing a list? If the LinkedStyle did not
    # take, the generated documents would have unbulleted "bullets" and nothing
    # would say so.
    $probe = $tblGrid.Cell(1, 1).Range.Paragraphs.Item(2).Range.ListFormat.ListType
    if ($probe -eq 0) {
        Write-Warning ("'JD Bullet' is not linked to a list template; applying the list directly " +
                       "as a fallback.")
        foreach ($r in 1..$GRID_ROWS) {
            foreach ($c in @(1, 3)) {
                $tblGrid.Cell($r, $c).Range.Paragraphs.Item(2).Range.ListFormat.ApplyListTemplateWithLevel(
                    $lt, $false, $wdListApplyToWholeList, $wdWord10ListBehavior)
            }
        }
    }

    # The grid must be reachable the way the VBA reaches it, and its first row
    # must present exactly two slot cells.
    $gridViaBookmark = $doc.Bookmarks.Item('bmCategoryGrid').Range.Tables.Item(1)
    if ($gridViaBookmark.Rows.Count -ne $GRID_ROWS) {
        throw "bmCategoryGrid does not resolve to the $GRID_ROWS-row grid table."
    }
    $slotCount = 0
    foreach ($c in 1..3) {
        if ($gridViaBookmark.Cell(1, $c).Range.Paragraphs.Item(1).Style.NameLocal -eq 'JD Category Heading') {
            $slotCount++
        }
    }
    if ($slotCount -ne 2) { throw "Expected 2 slot cells in the grid's first row, found $slotCount." }

    # =====================================================================
    # WRITE
    # =====================================================================
    $outDir = Split-Path $OutputPath -Parent
    if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
    if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }

    $doc.SaveAs2($OutputPath, $wdFormatDocumentDefault)
    $pageCount = $doc.ComputeStatistics(2)
    $tableCount = $doc.Tables.Count
    $doc.Close($wdDoNotSaveChanges)

    Write-Host "  bookmarks : $($requiredBookmarks.Count)"
    Write-Host "  styles    : $($requiredStyles.Count)"
    Write-Host "  tables    : $tableCount"
    Write-Host "  grid      : $GRID_ROWS rows x 2 slots (the anchor block)"
    Write-Host "  pages     : $pageCount (empty template)"
    Write-Host "Template written: $OutputPath"
}
catch {
    # A raw COM HRESULT ("0x800A1200") with no location is close to useless when
    # the script is several hundred lines of Word automation. Re-throw with the line.
    throw ("Build-Template failed at line {0}: {1}`n  {2}" -f `
           $_.InvocationInfo.ScriptLineNumber, $_.Exception.Message, $_.InvocationInfo.Line.Trim())
}
finally {
    Close-OfficeSession -Session $session
}
