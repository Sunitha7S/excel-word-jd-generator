Attribute VB_Name = "modCategoryEngine"
'==============================================================================
' modCategoryEngine - turning N responsibility categories into a laid-out grid.
'
' THE LAYOUT
'   The template arranges categories two-up: one table whose every row is
'   [ slot | spacer | slot ]. The spacer is a narrow empty cell that creates the
'   gutter between the two columns. One table row therefore carries two
'   categories, and "how many rows does this document need" is
'   ceiling(categories / slots-per-row).
'
' WHAT IS READ FROM THE TEMPLATE, AND WHY
'   Nothing about the geometry is written in this file. The engine asks the
'   document:
'     * which table is the grid?          -> the one containing bmCategoryGrid
'     * how many slots does a row carry?  -> count the cells whose first
'                                            paragraph uses the category heading
'                                            style; the spacer does not
'     * how many rows does the design
'       ship before anything is added?    -> Rows.Count, read BEFORE the first
'                                            clone, and stored on the document
'
'   A designer can re-issue the template three-up, or with three shipped rows
'   instead of two, and this code does not change. That is the difference
'   between a generator and a script that happens to work on one file.
'
' NUMBERING
'   "01", "02", ... is applied from the slot's POSITION in the grid, never read
'   from the data. Categories cannot therefore be numbered wrongly, duplicated
'   or skipped by a data-entry mistake, and a re-ordered spreadsheet renumbers
'   itself.
'==============================================================================
Option Explicit

Private Const MAX_GROW_ITERATIONS As Long = 64      ' a guard, not a limit

'------------------------------------------------------------------------------
' Build the whole responsibilities grid for one record.
' Returns the number of grid rows the TEMPLATE shipped, which is what the
' pagination engine calls the anchor block. Returns 0 if the grid is not found.
'------------------------------------------------------------------------------
Public Function BuildGrid(ByVal doc As Object, ByVal jd As clsJobDescription, _
                          ByVal result As clsGenerationResult) As Long

    Dim grid As Object
    Set grid = GridTable(doc)
    If grid Is Nothing Then
        result.AddProblem "The template's responsibility grid could not be located " & _
                          "(bookmark '" & modConfig.BM_GRID & "' is not inside a table)."
        Exit Function
    End If

    Dim slotIndices As Variant
    slotIndices = SlotCellIndices(grid.Rows(1))
    Dim slotsPerRow As Long
    slotsPerRow = UBound(slotIndices) - LBound(slotIndices) + 1
    If slotsPerRow < 1 Then
        result.AddProblem "No category slots were found in the grid's first row. Every slot cell's " & _
                          "first paragraph must use the '" & modConfig.STYLE_CATEGORY_HEADING & "' style."
        Exit Function
    End If

    ' Read BEFORE growing. This is the approved design's own row count, and it is
    ' the only structural fact pagination needs.
    Dim baseRows As Long
    baseRows = grid.Rows.Count
    SetDocumentVariable doc, modConfig.DOCVAR_BASE_ROWS, CStr(baseRows)
    SetDocumentVariable doc, modConfig.DOCVAR_CATEGORIES, CStr(jd.CategoryCount)
    SetDocumentVariable doc, modConfig.DOCVAR_LEVEL, jd.JobLevel

    Dim rowsNeeded As Long
    rowsNeeded = CeilingDiv(jd.CategoryCount, slotsPerRow)

    GrowTo doc, grid, rowsNeeded, slotIndices, result
    ShrinkTo grid, rowsNeeded

    FillSlots doc, grid, slotIndices, jd

    ' A BOOKMARK IS A RANGE, AND REPLACING THE TEXT OF A RANGE DELETES IT.
    '
    ' bmCategoryGrid lives on the first paragraph of the first slot cell, which
    ' FillSlot has just overwritten - so at this point the marker that identifies
    ' the grid no longer exists. The pagination engine then finds no grid, skips
    ' every rule that applies to one, and produces a document that looks
    ' plausible because Word's own defaults are not unreasonable. Nothing fails;
    ' the engine simply does not run. Re-establishing the bookmark here is what
    ' keeps the grid findable for the rest of the document's life.
    If Not RestoreGridBookmark(doc, grid, slotIndices) Then
        result.AddProblem "The category grid bookmark could not be re-established after filling; " & _
                          "pagination would run without knowing where the grid is."
        Exit Function
    End If

    result.AddNote "Grid: " & jd.CategoryCount & " categories in " & grid.Rows.Count & " rows of " & _
                   slotsPerRow & " (template ships " & baseRows & " rows)."
    BuildGrid = baseRows
End Function

'------------------------------------------------------------------------------
' Put bmCategoryGrid back over the first slot cell's heading paragraph.
'------------------------------------------------------------------------------
Private Function RestoreGridBookmark(ByVal doc As Object, ByVal grid As Object, _
                                     ByVal slotIndices As Variant) As Boolean
    On Error GoTo Failed

    Dim firstSlot As Object
    Set firstSlot = grid.Rows(1).Cells(CLng(slotIndices(LBound(slotIndices))))

    Dim content As Object, headPara As Object, rng As Object
    Set content = modBookmarkMapper.CellContentRange(doc, firstSlot)
    Set headPara = content.Paragraphs(1)
    Set rng = doc.Range(headPara.Range.Start, headPara.Range.End - 1)

    doc.Bookmarks.Add modConfig.BM_GRID, rng
    RestoreGridBookmark = doc.Bookmarks.Exists(modConfig.BM_GRID)
    Exit Function
Failed:
    RestoreGridBookmark = False
End Function

'------------------------------------------------------------------------------
' The grid table: the table that the bmCategoryGrid bookmark sits inside.
'
' Range.Tables(1) returns the INNERMOST table containing the range, which is the
' right answer here and would not be if the grid were ever nested. Document
' .Tables, by contrast, only ever lists top-level tables - a distinction that
' matters again in the pagination engine.
'------------------------------------------------------------------------------
Public Function GridTable(ByVal doc As Object) As Object
    On Error GoTo NotFound
    If Not doc.Bookmarks.Exists(modConfig.BM_GRID) Then Exit Function
    Set GridTable = doc.Bookmarks(modConfig.BM_GRID).Range.Tables(1)
    Exit Function
NotFound:
    Set GridTable = Nothing
End Function

'------------------------------------------------------------------------------
' Which cells of a row are category slots.
'
' Identified by the STYLE of the cell's first paragraph, not by cell number and
' not by width. A style is a deliberate mark the template author applied; a
' width is a coincidence that a later design tweak can break. Returns a
' zero-based array of 1-based cell indices.
'------------------------------------------------------------------------------
Public Function SlotCellIndices(ByVal rw As Object) As Variant
    Dim n As Long, i As Long, cellCount As Long
    cellCount = rw.Cells.Count
    If cellCount < 1 Then
        SlotCellIndices = Array()
        Exit Function
    End If

    ' ReDim x(0 To -1) is error 9, not an empty array - hence the guard above.
    Dim found() As Long
    ReDim found(0 To cellCount - 1)

    For i = 1 To cellCount
        If IsSlotCell(rw.Cells(i)) Then
            found(n) = i
            n = n + 1
        End If
    Next i

    If n = 0 Then
        SlotCellIndices = Array()
    Else
        ReDim Preserve found(0 To n - 1)
        SlotCellIndices = found
    End If
End Function

Private Function IsSlotCell(ByVal cel As Object) As Boolean
    On Error GoTo No
    IsSlotCell = (cel.Range.Paragraphs(1).style.NameLocal = modConfig.STYLE_CATEGORY_HEADING)
    Exit Function
No:
    IsSlotCell = False
End Function

Public Function CeilingDiv(ByVal numerator As Long, ByVal denominator As Long) As Long
    If denominator <= 0 Then Exit Function
    If numerator <= 0 Then Exit Function
    CeilingDiv = -Int(-CDbl(numerator) / CDbl(denominator))
End Function

'------------------------------------------------------------------------------
' Add rows until the grid is big enough.
'
' Rows.Add copies the STRUCTURE of the table's last row - cell count, column
' widths, borders, shading, cell padding - but not its content. That is exactly
' what is wanted: the geometry comes from the design, and the content is written
' by FillSlots a moment later.
'
' The alternative that suggests itself, copying the source row's FormattedText
' into the new row, is a trap worth naming because it is the obvious thing to
' try. A cell's range ends with the end-of-cell marker, so the copy arrives one
' paragraph longer than the source; every paragraph index in the cloned cell is
' then off by one, and a fill routine that writes "paragraph 1 is the heading,
' the rest are bullets" puts the heading into a stray empty paragraph and hands
' the bullets the heading's un-bulleted formatting. The visible symptom is a
' cloned category that renders with no bullets at all, which looks like a
' styling bug and is actually an off-by-one.
'
' A newly added row's cells carry no styles, so the slot cells are stamped with
' the category heading style here. That is what makes the new row a slot row as
' far as SlotCellIndices is concerned.
'------------------------------------------------------------------------------
Private Sub GrowTo(ByVal doc As Object, ByVal grid As Object, ByVal rowsNeeded As Long, _
                   ByVal slotIndices As Variant, ByVal result As clsGenerationResult)

    Dim guard As Long
    Do While grid.Rows.Count < rowsNeeded
        guard = guard + 1
        If guard > MAX_GROW_ITERATIONS Then
            result.AddProblem "Gave up growing the responsibility grid after " & MAX_GROW_ITERATIONS & _
                              " rows; the template's grid table may be malformed."
            Exit Do
        End If

        grid.Rows.Add

        Dim newRow As Object, i As Long, cellIdx As Long
        Set newRow = grid.Rows(grid.Rows.Count)
        For i = LBound(slotIndices) To UBound(slotIndices)
            cellIdx = CLng(slotIndices(i))
            If cellIdx <= newRow.Cells.Count Then
                modBookmarkMapper.ApplyStyle doc, newRow.Cells(cellIdx).Range, _
                                             modConfig.STYLE_CATEGORY_HEADING
            End If
        Next i
    Loop
End Sub

'------------------------------------------------------------------------------
' Remove surplus rows. A template row left in place but empty is the "phantom
' row" defect: it takes vertical space, it can carry a page break with it, and
' it reads as a category the reader cannot see.
'------------------------------------------------------------------------------
Private Sub ShrinkTo(ByVal grid As Object, ByVal rowsNeeded As Long)
    Do While grid.Rows.Count > rowsNeeded And grid.Rows.Count > 1
        grid.Rows(grid.Rows.Count).Delete
    Loop
End Sub

'------------------------------------------------------------------------------
' Write the categories into the slots, in reading order, and blank any trailing
' slot the data does not reach.
'
' An odd category count always leaves one slot empty - five categories in a
' two-up grid is three rows, six slots. The empty slot is KEPT rather than
' deleted so the column grid stays intact and the last category does not
' silently widen to the full page.
'------------------------------------------------------------------------------
Private Sub FillSlots(ByVal doc As Object, ByVal grid As Object, ByVal slotIndices As Variant, _
                      ByVal jd As clsJobDescription)

    Dim position As Long, r As Long, i As Long, cellIdx As Long
    Dim rowCount As Long, rw As Object
    rowCount = grid.Rows.Count

    For r = 1 To rowCount
        Set rw = grid.Rows(r)
        For i = LBound(slotIndices) To UBound(slotIndices)
            cellIdx = CLng(slotIndices(i))
            If cellIdx <= rw.Cells.Count Then
                position = position + 1
                If position <= jd.CategoryCount Then
                    FillSlot doc, rw.Cells(cellIdx), position, jd.Category(position)
                Else
                    ClearSlot doc, rw.Cells(cellIdx)
                End If
            End If
        Next i
    Next r
End Sub

'------------------------------------------------------------------------------
' One slot: a numbered heading followed by its bullets.
'
' The whole block - heading and every bullet - is written in a SINGLE text
' assignment, with carriage returns creating the paragraphs. Writing the bullets
' one at a time would be one COM round trip per bullet and one reflow per
' insertion; a seven-category document with eight bullets each is 56 of them
' against 7.
'
' Styles are then applied to two ranges: paragraph 1, and everything after it.
' Two more calls, regardless of how long the list is.
'------------------------------------------------------------------------------
Public Sub FillSlot(ByVal doc As Object, ByVal cel As Object, ByVal position As Long, _
                    ByVal cat As clsCategory)

    ' Clear whatever the template or a previous fill left behind. Deleting the
    ' content range - which excludes the end-of-cell marker - always leaves
    ' exactly one empty paragraph, which is the state the write below assumes.
    Dim rng As Object
    Set rng = modBookmarkMapper.CellContentRange(doc, cel)
    rng.Delete

    Set rng = modBookmarkMapper.CellContentRange(doc, cel)
    rng.Text = cat.ToParagraphBlock(position)

    ' Re-resolve: the assignment above changed the cell's extent.
    Set rng = modBookmarkMapper.CellContentRange(doc, cel)

    Dim headRng As Object
    Set headRng = doc.Range(rng.Paragraphs(1).Range.Start, rng.Paragraphs(1).Range.End - 1)
    modBookmarkMapper.ClearListFormatting headRng
    modBookmarkMapper.ApplyStyle doc, headRng, modConfig.STYLE_CATEGORY_HEADING

    If rng.Paragraphs.Count >= 2 Then
        Dim bodyRng As Object
        Set bodyRng = doc.Range(rng.Paragraphs(2).Range.Start, rng.End)
        modBookmarkMapper.ApplyBulletStyle doc, bodyRng
    End If
End Sub

'------------------------------------------------------------------------------
' Blank an unused slot without destroying it.
'
' Emptying the text is not enough, twice over.
'
' The surviving paragraph keeps whatever list formatting it had and renders as a
' lone bullet in the middle of white space - the "stray bullet" defect. And it
' keeps the category heading style, which in this template carries the panel's
' wash and its brand-coloured top bar: the unused half of the last row would
' print as an empty box with a lid on it.
'
' So the paragraph is stripped of numbering AND moved to the blank-slot style,
' which has no decoration of any kind. The cell stops being recognisable as a
' slot at that point, which is harmless: slot detection has already run, and an
' empty slot has no heading to strand and no bullets to keep it with.
'------------------------------------------------------------------------------
Public Sub ClearSlot(ByVal doc As Object, ByVal cel As Object)
    Dim rng As Object
    Set rng = modBookmarkMapper.CellContentRange(doc, cel)
    rng.Delete

    Set rng = modBookmarkMapper.CellContentRange(doc, cel)
    modBookmarkMapper.ClearListFormatting rng
    modBookmarkMapper.ApplyStyle doc, rng, modConfig.STYLE_SLOT_BLANK
End Sub

'------------------------------------------------------------------------------
' Document variables are name/value pairs stored inside the .docx itself. They
' let the category engine hand a fact to the pagination engine - and to the test
' harness, which reads the finished file long after this code has exited -
' without a global, and without either side having to be called in a particular
' order.
'------------------------------------------------------------------------------
Public Sub SetDocumentVariable(ByVal doc As Object, ByVal name As String, ByVal value As String)
    On Error Resume Next
    doc.Variables(name).value = value
    If Err.Number <> 0 Then
        Err.Clear
        doc.Variables.Add name, value
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Public Function GetDocumentVariable(ByVal doc As Object, ByVal name As String, _
                                    ByVal fallback As String) As String
    On Error GoTo Missing
    GetDocumentVariable = doc.Variables(name).value
    Exit Function
Missing:
    GetDocumentVariable = fallback
End Function
