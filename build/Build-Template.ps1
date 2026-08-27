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
        +--------------------------------------------------+
        | HELVARA GROUP                          [logo]    |  masthead
        | Job Description                                   |
        +--------------------------------------------------+
        |            TITLE & REPORTING LINE                |  band
        | TITLE:      ...        JOB FAMILY: ...           |
        | DEPARTMENT: ...        JOB LEVEL:  ...           |
        | REPORTS TO: ...        LOCATION:   ...           |
        +------------------------+-------------------------+
        | ROLE PURPOSE           | ROLE SUMMARY            |  two-up panels
        +------------------------+-------------------------+
        |            KEY RESPONSIBILITIES                  |  band
        | 01 Category      |     | 02 Category             |  grid row 1
        | 03 Category      |     | 04 Category             |  grid row 2
        |            disclaimer                            |
        ---------------- page break ------------------------
        | QUALIFICATIONS         | EXPERIENCE              |
        | SKILLS AND KNOWLEDGE   | KEY COMPETENCIES        |
        |            EMPLOYEE CONSENT                      |  band
        | consent text           | Name / Sign / Date      |
        | LINE MANAGER           | HEAD OF PEOPLE & CULTURE|  bands
        |   Name / Sign / Date   |   Name / Sign / Date    |
        +--------------------------------------------------+

    The masthead is a TABLE AT THE TOP OF THE BODY, not a Word header. That is
    what makes it appear on page one and nowhere else, without depending on a
    "different first page" setting that a later edit could switch off.

    HOW A PANEL IS DRAWN
    --------------------
    Each two-up panel - a role narrative, a numbered category, a profile block -
    is a light wash with a thick brand-coloured bar across the top and a hairline
    down the other three sides. That decoration is carried by the PARAGRAPH
    STYLES, not by the cell:

        JD Category Heading / JD Panel Heading  wash + top bar + side hairlines
        JD Bullet / JD Body                     wash + side and bottom hairlines

    Word merges consecutive paragraphs that share a border definition into a
    single box, so a heading followed by nine bullets draws as one panel with one
    top bar and one bottom edge - not ten stacked boxes.

    Doing it this way rather than shading the cell buys two things. The panel
    stops at the last line of text instead of filling the cell, so the cell's
    bottom padding becomes real white space BETWEEN the panels of successive grid
    rows. And because the look lives in a style, it survives the generator
    deleting and rewriting every paragraph in the cell.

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
$wdLineWidth300pt          = 24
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
$wdPreferredWidthPoints    = 3

# ---------------------------------------------------------------- palette
#
# Word stores a colour as BGR packed into a Long, not as RGB - blue is the HIGH
# byte. Getting that backwards produces a document that is the right design in
# the wrong colours, which is a surprisingly hard bug to see.
function ConvertTo-WdColor([int]$r, [int]$g, [int]$b) { return ($b * 65536) + ($g * 256) + $r }

# A muted teal corporate palette: one strong colour for the bands and panel
# bars, two tints for the label and panel washes, and two near-blacks for text.
# Every value used anywhere in the document is here; nothing below invents one.
$colBrand      = ConvertTo-WdColor  47  90  99    # #2F5A63  bands, panel top bars, labels
$colBrandLight = ConvertTo-WdColor  73 131 142    # #49838E  strapline, band edging
$colLabelWash  = ConvertTo-WdColor 234 241 242    # #EAF1F2  behind field labels
$colPanelWash  = ConvertTo-WdColor 250 250 250    # #FAFAFA  behind the two-up panels
$colNoteWash   = ConvertTo-WdColor 242 242 242    # #F2F2F2  behind the disclaimer
$colHeadInk    = ConvertTo-WdColor   0  16  15    # #00100F  panel headings
$colBodyInk    = ConvertTo-WdColor  36  51  58    # #24333A  body text and bullets
$colHairline   = ConvertTo-WdColor 226 229 231    # #E2E5E7  every cell and panel edge
$colNoteRule   = ConvertTo-WdColor 215 222 224    # #D7DEE0  the disclaimer's edge
$colNoteInk    = ConvertTo-WdColor  90 106 112    # #5A6A70  the disclaimer's text
$colWhite      = ConvertTo-WdColor 255 255 255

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
    $ps.HeaderDistance = 35
    $ps.FooterDistance = 35

    $usableWidth = [math]::Round($ps.PageWidth - $ps.LeftMargin - $ps.RightMargin, 1)   # 540

    # The two-up geometry, quoted once and used everywhere below.
    $GUTTER = 10.0
    $PANEL  = [math]::Round(($usableWidth - $GUTTER) / 2, 1)                            # 265

    # Cell padding. Half a point either side; the visible inset inside a panel
    # comes from the paragraph border's own distance settings instead, so that
    # the wash reaches the panel edge rather than stopping short of it.
    $PAD_X = 0.5

    # The white space between one grid row's panels and the next. It is cell
    # BOTTOM PADDING, which sits outside the paragraph border box and therefore
    # outside the panel.
    $ROW_GAP = 14.0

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

    # Give a style the panel decoration. $TopBar draws the thick brand bar that
    # opens a panel; $Bottom closes it. The distances hold the text off the
    # border so the wash has a margin inside the box.
    function Set-PanelDecoration {
        param([object]$Style, [bool]$TopBar, [bool]$Bottom)

        $b = $Style.Borders
        foreach ($side in @($wdBorderLeft, $wdBorderRight)) {
            $b.Item($side).LineStyle = $wdLineStyleSingle
            $b.Item($side).LineWidth = $wdLineWidth050pt
            $b.Item($side).Color = $colHairline
        }
        if ($TopBar) {
            $b.Item($wdBorderTop).LineStyle = $wdLineStyleSingle
            $b.Item($wdBorderTop).LineWidth = $wdLineWidth300pt
            $b.Item($wdBorderTop).Color = $colBrand
        }
        else {
            $b.Item($wdBorderTop).LineStyle = $wdLineStyleNone
        }
        if ($Bottom) {
            $b.Item($wdBorderBottom).LineStyle = $wdLineStyleSingle
            $b.Item($wdBorderBottom).LineWidth = $wdLineWidth050pt
            $b.Item($wdBorderBottom).Color = $colHairline
        }
        else {
            $b.Item($wdBorderBottom).LineStyle = $wdLineStyleNone
        }
        $b.DistanceFromLeft = 6
        $b.DistanceFromRight = 6
        $b.DistanceFromTop = 5
        $b.DistanceFromBottom = 5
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

    # --- the section bands -------------------------------------------------
    # White on the brand colour, centred, spanning the full width of the row
    # they sit in. The shading and the border come from the CELL, so the band
    # fills its row edge to edge; these styles only carry the type.
    New-JdStyle -Doc $doc -Name 'JD Band' -Size 9 -Bold $true -Color $colWhite `
        -Alignment $wdAlignParagraphCenter | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Band Small' -Size 8.5 -Bold $true -Color $colWhite `
        -Alignment $wdAlignParagraphCenter | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Band Plain' -Size 8 -Bold $true -Color $colWhite `
        -Alignment $wdAlignParagraphCenter | Out-Null

    # --- the panels --------------------------------------------------------
    # JD Panel Heading and JD Category Heading are visually identical and
    # structurally distinct. The second is the MARKER the category engine looks
    # for when it asks a row which of its cells are category slots, so it must
    # never be applied to anything that is not a slot.
    $stPanelHead = New-JdStyle -Doc $doc -Name 'JD Panel Heading' -Size 8.5 -Bold $true `
        -Color $colHeadInk -SpaceAfter 2 -ShadingColor $colPanelWash
    Set-PanelDecoration -Style $stPanelHead -TopBar $true -Bottom $false

    $stCatHead = New-JdStyle -Doc $doc -Name 'JD Category Heading' -Size 8.5 -Bold $true `
        -Color $colHeadInk -SpaceAfter 2 -ShadingColor $colPanelWash
    Set-PanelDecoration -Style $stCatHead -TopBar $true -Bottom $false

    # Bullets sit 13pt in with a 10pt hanging indent, so the glyph is at 3pt and
    # the text lines up at 13pt. Those three numbers also appear on the list
    # level below; they have to agree, or the first line of a bullet starts in a
    # different place from the ones that wrap.
    $stBullet = New-JdStyle -Doc $doc -Name 'JD Bullet' -Size 8 -Color $colBodyInk `
        -SpaceAfter 1.5 -LeftIndent 13 -FirstLineIndent -10 -ShadingColor $colPanelWash
    Set-PanelDecoration -Style $stBullet -TopBar $false -Bottom $true

    $stBody = New-JdStyle -Doc $doc -Name 'JD Body' -Size 8 -Color $colBodyInk `
        -SpaceAfter 1.5 -ShadingColor $colPanelWash
    Set-PanelDecoration -Style $stBody -TopBar $false -Bottom $true

    # An unused category slot. No wash and no bar, so an odd category count
    # leaves clean white space rather than an empty box with a brand-coloured
    # lid on it.
    New-JdStyle -Doc $doc -Name 'JD Slot Blank' -Size 8 -Color $colBodyInk | Out-Null

    # --- the masthead ------------------------------------------------------
    New-JdStyle -Doc $doc -Name 'JD Brand' -Size 15 -Bold $true -Color $colBrand `
        -SpaceAfter 0.5 | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Brand Sub' -Size 11 -Color $colBrandLight | Out-Null

    # --- form fields -------------------------------------------------------
    New-JdStyle -Doc $doc -Name 'JD Field Label' -Size 8 -Bold $true -Color $colBrand | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Field Value' -Size 8 -Color $colBodyInk | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Consent' -Size 8 -Color $colBodyInk | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Signature Label' -Size 8 -Bold $true -Color $colBrand | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Signature Line' -Size 8 -Color $colBodyInk | Out-Null

    # The disclaimer is deliberately the smallest type in the document: it is a
    # standing legal note, not something the reader is meant to stop at.
    New-JdStyle -Doc $doc -Name 'JD Disclaimer' -Size 5.5 -Bold $true -Italic $true `
        -Color $colNoteInk -Alignment $wdAlignParagraphCenter | Out-Null

    # --- spacers -----------------------------------------------------------
    # The separator that keeps two consecutive tables from welding into one. At
    # body-copy size it doubles as the gap between sections, which is where the
    # document's vertical rhythm comes from.
    New-JdStyle -Doc $doc -Name 'JD Table Gap' -Size 11 -Color $colBodyInk | Out-Null
    New-JdStyle -Doc $doc -Name 'JD Tight Gap' -Size 2 -Color $colBodyInk | Out-Null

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
    # bullet character is what makes this a bullet list, and the probe near the
    # end of this script verifies that it worked rather than assuming it.
    #
    # Note the explicit [string] cast. A PowerShell [char] handed to a COM
    # property arrives as its numeric VARIANT, and the bullet then renders as the
    # literal text "8226" on every line of every document.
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
    # An empty paragraph between them keeps them apart. At JD Table Gap's size it
    # is also the gap between one section and the next, so the separator that
    # exists for a structural reason is the same one that sets the rhythm.
    function Add-JdTable {
        param([object]$Doc, [int]$Rows, [int]$Cols, [string]$GapStyle = 'JD Table Gap')
        $p = Get-TailParagraph -Doc $Doc

        $n = $Doc.Paragraphs.Count
        if ($n -ge 2 -and $Doc.Paragraphs.Item($n - 1).Range.Information($wdWithinTable)) {
            $p.Range.Style = $Doc.Styles.Item($GapStyle)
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

    # Draw one of a cell's four borders.
    function Set-CellBorder {
        param([object]$Cell, [int]$Which, [int]$Color, [int]$Width)
        $border = $Cell.Borders.Item($Which)
        $border.LineStyle = $wdLineStyleSingle
        $border.LineWidth = $Width
        $border.Color = $Color
    }

    function Set-CellBox {
        param([object]$Cell, [int]$Color, [int]$Width)
        foreach ($b in @($wdBorderTop, $wdBorderLeft, $wdBorderBottom, $wdBorderRight)) {
            Set-CellBorder -Cell $Cell -Which $b -Color $Color -Width $Width
        }
    }

    function Clear-CellBorders {
        param([object]$Cell)
        foreach ($b in @($wdBorderTop, $wdBorderLeft, $wdBorderBottom, $wdBorderRight)) {
            $Cell.Borders.Item($b).LineStyle = $wdLineStyleNone
        }
    }

    # Widths are assigned CELL BY CELL rather than through Columns.Item(n).Width.
    # Word refuses the column-level assignment on any table whose rows do not all
    # share a width ("Cannot access individual columns in this collection because
    # the table has mixed cell widths"), which includes every table that has, or
    # will have, a merged cell. Setting each cell's preferred width in points is
    # unconditional, and it is what actually survives a merge.
    function Set-ColumnWidths {
        param([object]$Table, [double[]]$Widths, [int]$FirstRow = 1)
        $Table.PreferredWidthType = $wdPreferredWidthPoints
        $Table.PreferredWidth = ($Widths | Measure-Object -Sum).Sum
        $rowCount = $Table.Rows.Count
        for ($r = $FirstRow; $r -le $rowCount; $r++) {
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

    # A full-width section band: white on brand, centred, filling its cell.
    function Set-BandCell {
        param([object]$Doc, [object]$Cell, [string]$Caption, [string]$StyleName = 'JD Band',
              [int]$EdgeColor = -1)
        Set-CellParagraphs -Doc $Doc -Cell $Cell -Texts @($Caption) -StyleNames @($StyleName)
        $Cell.Shading.BackgroundPatternColor = $colBrand
        $edge = if ($EdgeColor -ge 0) { $EdgeColor } else { $colBrand }
        Set-CellBox -Cell $Cell -Color $edge -Width $wdLineWidth050pt
    }

    # A two-up panel: a heading with the brand bar over it, then the content
    # paragraph the generator fills. The wash and the box come from the styles.
    function Set-PanelCell {
        param([object]$Doc, [object]$Cell, [string]$Heading, [string]$Placeholder,
              [string]$BodyStyle, [string]$Bookmark, [string]$HeadStyle = 'JD Panel Heading')
        Set-CellParagraphs -Doc $Doc -Cell $Cell -Texts @($Heading, $Placeholder) `
                           -StyleNames @($HeadStyle, $BodyStyle)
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
    # =====================================================================
    $tblBrand = Add-JdTable -Doc $doc -Rows 1 -Cols 2
    $wBrandText = 340.0
    Set-ColumnWidths -Table $tblBrand -Widths @($wBrandText, ($usableWidth - $wBrandText))
    Set-CellPadding -Table $tblBrand -Top 0 -Bottom 0 -Left $PAD_X -Right $PAD_X

    Set-CellParagraphs -Doc $doc -Cell $tblBrand.Cell(1, 1) `
        -Texts @('HELVARA GROUP', 'JOB DESCRIPTION') `
        -StyleNames @('JD Brand', 'JD Brand Sub')

    $logoRange = Get-CellContentRange -Cell $tblBrand.Cell(1, 2)
    $logoRange.ParagraphFormat.Alignment = $wdAlignParagraphRight
    $shape = $logoRange.InlineShapes.AddPicture($logoPath, $false, $true, $logoRange)
    $shape.LockAspectRatio = -1

    # SIZING A PICTURE IS TWO TRAPS IN ONE LINE.
    #
    # First, assigning InlineShape.Height directly is rejected here ("Command
    # failed"). Word wants the change expressed as a percentage instead.
    #
    # Second - and this is the one that produced a logo three times the width of
    # the page - ScaleHeight is a percentage of the picture's NATURAL size, while
    # .Height reports its CURRENT size. Word shrinks a picture on insertion to
    # fit the cell it lands in, so those two disagree from the moment the picture
    # exists, and "46.5 / current * 100" is then a percentage of the wrong
    # number. Dividing the current height by the current scale recovers the
    # natural height, which is what the percentage is actually measured against.
    $naturalHeight = $shape.Height / ($shape.ScaleHeight / 100.0)
    $logoScale = (46.5 / $naturalHeight) * 100.0
    $shape.ScaleHeight = $logoScale
    $shape.ScaleWidth  = $logoScale

    # =====================================================================
    # BODY 2 - title and reporting line
    #
    # The band is row one of this table rather than a paragraph above it, so it
    # sits directly on the grid with no seam. Labels get their own pale wash;
    # every cell is boxed in a hairline.
    # =====================================================================
    $tblId = Add-JdTable -Doc $doc -Rows 4 -Cols 4
    $wIdLabel = 75.0
    $wIdValue = [math]::Round(($usableWidth / 2) - $wIdLabel, 2)          # 195
    $idWidths = @($wIdLabel, $wIdValue, $wIdLabel, ($usableWidth - (2 * $wIdLabel) - $wIdValue))
    Set-ColumnWidths -Table $tblId -Widths $idWidths
    Set-CellPadding -Table $tblId -Top 1.5 -Bottom 1.5 -Left 3 -Right 3
    $tblId.Range.Cells.VerticalAlignment = $wdCellAlignVerticalCenter

    # Merge row one into a single full-width band. Widths are set BEFORE the
    # merge so the merged cell inherits their sum, and the unmerged rows are
    # re-asserted afterwards because a merge makes Word recompute the whole
    # table's column geometry.
    for ($i = 1; $i -lt 4; $i++) {
        $tblId.Rows.Item(1).Cells.Item(1).Merge($tblId.Rows.Item(1).Cells.Item(2))
    }
    $bandCell = $tblId.Rows.Item(1).Cells.Item(1)
    $bandCell.PreferredWidthType = $wdPreferredWidthPoints
    $bandCell.PreferredWidth = $usableWidth
    Set-ColumnWidths -Table $tblId -Widths $idWidths -FirstRow 2

    Set-BandCell -Doc $doc -Cell $bandCell -Caption 'TITLE & REPORTING LINE'

    # Field order follows the layout convention: identity down the left,
    # classification and reporting down the right.
    $identity = @(
        @{ r = 2; c = 1; label = 'TITLE:';       bm = 'bmTitle';      ph = '<Job Title>' },
        @{ r = 2; c = 3; label = 'JOB FAMILY:';  bm = 'bmJobFamily';  ph = '<Job Family>' },
        @{ r = 3; c = 1; label = 'DEPARTMENT:';  bm = 'bmDepartment'; ph = '<Department>' },
        @{ r = 3; c = 3; label = 'JOB LEVEL:';   bm = 'bmJobLevel';   ph = '<Level>' },
        @{ r = 4; c = 1; label = 'REPORTS TO:';  bm = 'bmReportsTo';  ph = '<Reports To>' },
        @{ r = 4; c = 3; label = 'LOCATION:';    bm = 'bmLocation';   ph = '<Location>' }
    )
    foreach ($f in $identity) {
        $cells = $tblId.Rows.Item($f.r).Cells

        $labelCell = $cells.Item($f.c)
        Set-CellParagraphs -Doc $doc -Cell $labelCell -Texts @($f.label) `
                           -StyleNames @('JD Field Label')
        $labelCell.Shading.BackgroundPatternColor = $colLabelWash
        Set-CellBox -Cell $labelCell -Color $colHairline -Width $wdLineWidth050pt

        $valueCell = $cells.Item($f.c + 1)
        Set-CellParagraphs -Doc $doc -Cell $valueCell -Texts @($f.ph) -StyleNames @('JD Field Value')
        Set-CellBox -Cell $valueCell -Color $colHairline -Width $wdLineWidth050pt
        Add-CellBookmark -Doc $doc -Cell $valueCell -ParagraphIndex 1 -Name $f.bm
    }

    # =====================================================================
    # BODY 3 - role purpose / role summary, two-up
    # =====================================================================
    $tblRole = Add-JdTable -Doc $doc -Rows 1 -Cols 3
    Set-ColumnWidths -Table $tblRole -Widths @($PANEL, $GUTTER, $PANEL)
    Set-CellPadding -Table $tblRole -Top 0 -Bottom 0 -Left $PAD_X -Right $PAD_X

    Set-PanelCell -Doc $doc -Cell $tblRole.Cell(1, 1) -Heading 'ROLE PURPOSE' `
        -Placeholder '<Role Purpose>' -BodyStyle 'JD Body' -Bookmark 'bmRolePurpose'
    Set-PanelCell -Doc $doc -Cell $tblRole.Cell(1, 3) -Heading 'ROLE SUMMARY' `
        -Placeholder '<Role Summary>' -BodyStyle 'JD Body' -Bookmark 'bmRoleSummary'
    Set-CellParagraphs -Doc $doc -Cell $tblRole.Cell(1, 2) -Texts @('') -StyleNames @('Normal')

    # =====================================================================
    # BODY 4 - the KEY RESPONSIBILITIES band
    # =====================================================================
    $tblRespBand = Add-JdTable -Doc $doc -Rows 1 -Cols 1
    Set-ColumnWidths -Table $tblRespBand -Widths @($usableWidth)
    Set-CellPadding -Table $tblRespBand -Top 1.5 -Bottom 1.5 -Left $PAD_X -Right $PAD_X
    Set-BandCell -Doc $doc -Cell $tblRespBand.Cell(1, 1) -Caption 'KEY RESPONSIBILITIES' `
        -EdgeColor $colBrandLight

    # =====================================================================
    # BODY 5 - the responsibility grid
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
    # what is a category and what is not. The white space between one row's
    # panels and the next comes from the cells' bottom padding instead of from a
    # paragraph between two tables.
    # =====================================================================
    $GRID_ROWS = 2
    $tblGrid = Add-JdTable -Doc $doc -Rows $GRID_ROWS -Cols 3
    Set-ColumnWidths -Table $tblGrid -Widths @($PANEL, $GUTTER, $PANEL)
    Set-CellPadding -Table $tblGrid -Top 0 -Bottom $ROW_GAP -Left $PAD_X -Right $PAD_X

    for ($r = 1; $r -le $GRID_ROWS; $r++) {
        foreach ($c in @(1, 3)) {
            Set-CellParagraphs -Doc $doc -Cell $tblGrid.Cell($r, $c) `
                -Texts @('<Category>', '<Responsibility>') `
                -StyleNames @('JD Category Heading', 'JD Bullet')
        }
        # The spacer cell keeps a single Normal paragraph. That is what
        # distinguishes it from a slot: SlotCellIndices looks for the category
        # heading style, not for a cell number and not for a width.
        Set-CellParagraphs -Doc $doc -Cell $tblGrid.Cell($r, 2) -Texts @('') -StyleNames @('Normal')
    }

    # The bookmark that lets the generator find the grid at all.
    Add-CellBookmark -Doc $doc -Cell $tblGrid.Cell(1, 1) -ParagraphIndex 1 -Name 'bmCategoryGrid'

    # --- disclaimer, closing the responsibilities section --------------------
    # A tight gap above it: the grid's own bottom padding has already left room.
    $tblDisclaimer = Add-JdTable -Doc $doc -Rows 1 -Cols 1 -GapStyle 'JD Tight Gap'
    Set-ColumnWidths -Table $tblDisclaimer -Widths @($usableWidth)
    Set-CellPadding -Table $tblDisclaimer -Top 2 -Bottom 2 -Left 4 -Right 4
    $discCell = $tblDisclaimer.Cell(1, 1)
    Set-CellParagraphs -Doc $doc -Cell $discCell -Texts @('<Disclaimer>') `
                       -StyleNames @('JD Disclaimer')
    $discCell.Shading.BackgroundPatternColor = $colNoteWash
    Set-CellBox -Cell $discCell -Color $colNoteRule -Width $wdLineWidth050pt
    Add-CellBookmark -Doc $doc -Cell $discCell -ParagraphIndex 1 -Name 'bmDisclaimer'

    # =====================================================================
    # BODY 6 - candidate profile, opening on a page of its own
    # =====================================================================
    $tblProfileA = Add-JdTable -Doc $doc -Rows 1 -Cols 3
    Set-ColumnWidths -Table $tblProfileA -Widths @($PANEL, $GUTTER, $PANEL)
    Set-CellPadding -Table $tblProfileA -Top 0 -Bottom 0 -Left $PAD_X -Right $PAD_X
    Set-PanelCell -Doc $doc -Cell $tblProfileA.Cell(1, 1) -Heading 'QUALIFICATIONS' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmQualifications'
    Set-PanelCell -Doc $doc -Cell $tblProfileA.Cell(1, 3) -Heading 'EXPERIENCE' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmExperience'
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
    Set-CellPadding -Table $tblProfileB -Top 0 -Bottom 0 -Left $PAD_X -Right $PAD_X
    Set-PanelCell -Doc $doc -Cell $tblProfileB.Cell(1, 1) -Heading 'SKILLS AND KNOWLEDGE' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmSkillsKnowledge'
    Set-PanelCell -Doc $doc -Cell $tblProfileB.Cell(1, 3) -Heading 'KEY COMPETENCIES' `
        -Placeholder '<Item>' -BodyStyle 'JD Bullet' -Bookmark 'bmKeyCompetencies'
    Set-CellParagraphs -Doc $doc -Cell $tblProfileB.Cell(1, 2) -Texts @('') -StyleNames @('Normal')

    # =====================================================================
    # BODY 7 - employee consent
    #
    # Band, then the acknowledgement on the left and a three-line signing block
    # on the right. The signing block is a NESTED table: the alternative is a
    # vertical merge of the left cell across three rows, and vertically merged
    # cells behave badly when a page break lands inside them.
    # =====================================================================
    $tblConsent = Add-JdTable -Doc $doc -Rows 2 -Cols 2
    $wConsentText = 265.25
    $consentWidths = @($wConsentText, ($usableWidth - $wConsentText))
    Set-ColumnWidths -Table $tblConsent -Widths $consentWidths
    Set-CellPadding -Table $tblConsent -Top 3 -Bottom 3 -Left 4 -Right 4

    $tblConsent.Rows.Item(1).Cells.Item(1).Merge($tblConsent.Rows.Item(1).Cells.Item(2))
    $consentBand = $tblConsent.Rows.Item(1).Cells.Item(1)
    $consentBand.PreferredWidthType = $wdPreferredWidthPoints
    $consentBand.PreferredWidth = $usableWidth
    Set-ColumnWidths -Table $tblConsent -Widths $consentWidths -FirstRow 2
    Set-BandCell -Doc $doc -Cell $consentBand -Caption 'EMPLOYEE CONSENT' -StyleName 'JD Band Small'

    $consentText = 'I confirm that I have read this job description and that its content has been ' +
                   'discussed with me. I accept the accountabilities set out in it. I understand ' +
                   'that it describes the role rather than an exhaustive list of duties, that it ' +
                   'may be reviewed and varied after consultation with me, and that it does not ' +
                   'form part of my contract of employment.'
    $consentCell = $tblConsent.Rows.Item(2).Cells.Item(1)
    Set-CellParagraphs -Doc $doc -Cell $consentCell -Texts @($consentText) -StyleNames @('JD Consent')
    Set-CellBox -Cell $consentCell -Color $colHairline -Width $wdLineWidth050pt
    Add-CellBookmark -Doc $doc -Cell $consentCell -ParagraphIndex 1 -Name 'bmEmployeeConsent'

    $signCell = $tblConsent.Rows.Item(2).Cells.Item(2)
    Set-CellBox -Cell $signCell -Color $colHairline -Width $wdLineWidth050pt
    $signRange = Get-CellContentRange -Cell $signCell
    $signRange.Collapse($wdCollapseStart)
    $tblSignInner = $doc.Tables.Add($signRange, 3, 2)
    $tblSignInner.AutoFitBehavior($wdAutoFitFixed)
    $wInnerLabel = 80.25
    Set-ColumnWidths -Table $tblSignInner -Widths @($wInnerLabel, ($usableWidth - $wConsentText - $wInnerLabel - 8))
    Set-CellPadding -Table $tblSignInner -Top 2 -Bottom 2 -Left 3 -Right 3

    $signRows = @('Name', 'Sign', 'Date')
    for ($i = 0; $i -lt $signRows.Count; $i++) {
        $labelCell = $tblSignInner.Cell($i + 1, 1)
        Set-CellParagraphs -Doc $doc -Cell $labelCell -Texts @($signRows[$i]) `
                           -StyleNames @('JD Signature Label')
        $labelCell.Shading.BackgroundPatternColor = $colLabelWash
        Set-CellBox -Cell $labelCell -Color $colHairline -Width $wdLineWidth050pt

        $valueCell = $tblSignInner.Cell($i + 1, 2)
        Set-CellParagraphs -Doc $doc -Cell $valueCell -Texts @('') -StyleNames @('JD Signature Line')
        Set-CellBox -Cell $valueCell -Color $colHairline -Width $wdLineWidth050pt
    }

    # =====================================================================
    # BODY 8 - approval, two signatory blocks side by side
    # =====================================================================
    $wSignLabel = 75.0
    $wSignValue = [math]::Round($PANEL - $wSignLabel, 2)
    $signWidths = @($wSignLabel, $wSignValue, $wSignLabel, ($usableWidth - (2 * $wSignLabel) - $wSignValue))
    $tblSign = Add-JdTable -Doc $doc -Rows 4 -Cols 4
    Set-ColumnWidths -Table $tblSign -Widths $signWidths
    Set-CellPadding -Table $tblSign -Top 2 -Bottom 2 -Left 4 -Right 4

    # Merge [label|value] on each side into one full-width band. The row is
    # re-fetched between merges: the first merge invalidates the cell collection
    # the second one would otherwise be indexing into.
    $tblSign.Rows.Item(1).Cells.Item(1).Merge($tblSign.Rows.Item(1).Cells.Item(2))
    $tblSign.Rows.Item(1).Cells.Item(2).Merge($tblSign.Rows.Item(1).Cells.Item(3))

    $bandWidths = @(($wSignLabel + $wSignValue), ($usableWidth - $wSignLabel - $wSignValue))
    for ($i = 1; $i -le 2; $i++) {
        $c = $tblSign.Rows.Item(1).Cells.Item($i)
        $c.PreferredWidthType = $wdPreferredWidthPoints
        $c.PreferredWidth = $bandWidths[$i - 1]
    }
    Set-ColumnWidths -Table $tblSign -Widths $signWidths -FirstRow 2

    Set-BandCell -Doc $doc -Cell $tblSign.Rows.Item(1).Cells.Item(1) -Caption 'LINE MANAGER' `
        -StyleName 'JD Band Plain'
    Set-BandCell -Doc $doc -Cell $tblSign.Rows.Item(1).Cells.Item(2) `
        -Caption 'HEAD OF PEOPLE & CULTURE' -StyleName 'JD Band Plain' -EdgeColor $colBrandLight

    for ($i = 0; $i -lt $signRows.Count; $i++) {
        $row = $i + 2
        foreach ($labelCellIndex in @(1, 3)) {
            $cells = $tblSign.Rows.Item($row).Cells

            $labelCell = $cells.Item($labelCellIndex)
            Set-CellParagraphs -Doc $doc -Cell $labelCell -Texts @($signRows[$i]) `
                               -StyleNames @('JD Signature Label')
            $labelCell.Shading.BackgroundPatternColor = $colLabelWash
            Set-CellBox -Cell $labelCell -Color $colHairline -Width $wdLineWidth050pt

            $valueCell = $cells.Item($labelCellIndex + 1)
            Set-CellParagraphs -Doc $doc -Cell $valueCell -Texts @('') -StyleNames @('JD Signature Line')
            Set-CellBox -Cell $valueCell -Color $colHairline -Width $wdLineWidth050pt
        }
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
        # "Page | " is laid down first, then the field is inserted at a known
        # offset from the start of the footer story.
        $Footer.Range.Text = 'Page | '
        $start = $Footer.Range.Start

        $r = $Footer.Range.Duplicate
        $r.SetRange($start + 7, $start + 7)
        $Doc.Fields.Add($r, $wdFieldEmpty, 'PAGE', $true) | Out-Null

        $Footer.Range.Font.Name = $FONT
        $Footer.Range.Font.Size = 8
        $Footer.Range.Font.Color = $colNoteInk
        $Footer.Range.ParagraphFormat.Alignment = $wdAlignParagraphRight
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

    $requiredStyles = @('JD Band', 'JD Band Small', 'JD Band Plain', 'JD Brand', 'JD Brand Sub',
                        'JD Body', 'JD Field Label', 'JD Field Value', 'JD Panel Heading',
                        'JD Category Heading', 'JD Slot Blank', 'JD Bullet', 'JD Disclaimer',
                        'JD Consent', 'JD Signature Label', 'JD Signature Line',
                        'JD Table Gap', 'JD Tight Gap')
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

    # Metadata is stamped on the CLOSED file. Word would rewrite docProps on its
    # own save, so the package has to be edited after Word has let go of it.
    Set-OoxmlProperties -Path $OutputPath -Title 'Job Description Template' `
        -Subject $script:JdProjectName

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
