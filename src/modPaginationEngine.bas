Attribute VB_Name = "modPaginationEngine"
'==============================================================================
' modPaginationEngine - deciding where the pages break.
'
' THE PROBLEM
'   A job description is not a fixed-length form. Two categories or fourteen,
'   one bullet each or twelve, a role summary of one line or of eight - the
'   document has to look deliberate in every case. Word will happily break a
'   heading away from the bullets underneath it, strand a disclaimer alone on a
'   page, or split a signature block down the middle, and none of that is
'   visible until somebody prints it.
'
' THE APPROACH: MEASURE, DO NOT PREDICT
'   Every rule below is expressed as a question about the LAID-OUT document -
'   "which page does this row start on?", "are this heading and its bullets on
'   the same page?" - and a correction applied only when the answer is wrong.
'   Nothing estimates a height in points, counts bullets to guess at a page, or
'   asks what job level is being built. There is not one "If Level = ..." in
'   this file, and there is not one hardcoded page number.
'
'   That matters because the alternative does not survive contact with real
'   data. A rule tuned to make L13 look right is a rule that will make L12 look
'   wrong the first time somebody adds a bullet.
'
' THE ONE STRUCTURAL FACT
'   How many rows the template's grid ships, captured by the category engine
'   before it cloned anything and stored on the document. Those rows are the
'   ANCHOR BLOCK. Rows the engine added are OVERFLOW. Re-issue the design with
'   three shipped rows instead of two and the behaviour follows the design.
'
' THE WORD CONSTRAINT THAT SHAPES EVERYTHING
'   Inside a table, KeepWithNext on ANY paragraph of a row binds the WHOLE ROW
'   to the row below it AND makes that row unsplittable. It does not bind just
'   that paragraph. So the obvious implementation of "keep a heading with its
'   content" - put KeepWithNext on the heading - actually welds two categories
'   together and throws both onto the next page. Verified empirically; it is why
'   keeps are CLEARED from grid rows by default and applied only where a
'   measurement proves a real failure.
'
' ORDER OF THE RULES
'   Each measured rule reads a layout the previous one produced, so the sequence
'   is load-bearing and is spelled out in Apply().
'==============================================================================
Option Explicit

' --- Word enumeration values, spelled out because the project is late-bound ---
Private Const WD_ROW_HEIGHT_AUTO   As Long = 0
Private Const WD_LIST_NO_NUMBERING As Long = 0
Private Const WD_WITHIN_TABLE      As Long = 12
Private Const WD_STATISTIC_PAGES   As Long = 2
Private Const WD_GOTO_PAGE         As Long = 1
Private Const WD_GOTO_ABSOLUTE     As Long = 1

' Corrections are re-measured after each change, because moving one row reflows
' everything below it. The loops are bounded: each pass either changes something
' it will not change again, or stops.
Private Const MAX_CORRECTION_PASSES As Long = 32

' Page breaks this engine inserted itself, as grid row indices. Only these may be
' withdrawn by the blank-page sweep - a break that came from the template is the
' designer's decision, and silently deleting it would be the tool overruling the
' design.
Private mEngineBreakRows As Collection

'==============================================================================
' ENTRY POINT
'==============================================================================
Public Sub Apply(ByVal doc As Object, ByVal baseGridRows As Long, ByVal result As clsGenerationResult)

    Set mEngineBreakRows = New Collection

    Dim grid As Object
    Set grid = modCategoryEngine.GridTable(doc)

    ' Always recorded, whether or not anything needed correcting. A pagination
    ' engine that only reports when it acts is one you cannot debug: "no note"
    ' then means both "nothing was wrong" and "the rule never ran".
    If grid Is Nothing Then
        result.AddNote "Pagination: no category grid found; only the generic rules will run."
    Else
        result.AddNote "Pagination: anchor block " & baseGridRows & " row(s), grid " & _
                       grid.Rows.Count & " row(s), overflow-starts-new-page=" & _
                       CStr(modConfig.OverflowStartsNewPage)
    End If

    ' 0. One repagination up front. Word lays out lazily; asking for a page
    '    number forces it. Doing it explicitly once means the measurements below
    '    read a settled layout instead of each triggering their own reflow.
    Repaginate doc

    ' 1. Baseline for every table that carries a list: rows sized to content and
    '    free to continue. This is what lets a long Qualifications block run over
    '    a page boundary instead of being clipped. Grid rows are overridden next.
    RelaxContentRows doc

    ' 2. Policy. Anchor rows may break at bullet level so they always START on
    '    the first responsibilities page; overflow rows travel whole so a later
    '    category is never cut in half.
    If Not grid Is Nothing Then ApplyGridRowPolicy doc, grid, baseGridRows

    ' 3. Measured: no heading left on a page without its opening bullets.
    If Not grid Is Nothing Then EnforceHeadingWithContent doc, grid, baseGridRows, result

    ' 4. Measured: a row too tall for any page must be released, or Word wastes
    '    the page above it and then splits the row anyway.
    If Not grid Is Nothing Then ReleaseOversizedRows doc, grid, result

    ' 5. Measured, and only if the layout policy asks for it: overflow begins
    '    after the anchor block. Done AFTER 3 and 4 because those two move rows,
    '    and forcing a break against a layout that is about to change costs a
    '    page.
    If Not grid Is Nothing And modConfig.OverflowStartsNewPage Then
        ForceOverflowToNextPage doc, grid, baseGridRows, result
    End If

    ' 6. Measured: the disclaimer closes the responsibilities section and must
    '    not be the only thing on its page.
    EnforceDisclaimerWithContent doc, result

    ' 7. Structural: consent and approval tables travel as single units.
    BindClosingBlock doc

    ' 8. Housekeeping, then an audit of the result.
    TrimTrailingEmptyParagraphs doc
    SweepBlankPages doc, result

    ' Repaginate before asking for the final count: ComputeStatistics reports
    ' whatever layout Word currently holds, and the trimming above invalidated it.
    Repaginate doc
    result.PageCount = PageCount(doc)
End Sub

'==============================================================================
' MEASUREMENT PRIMITIVES
'==============================================================================
Public Sub Repaginate(ByVal doc As Object)
    On Error Resume Next
    doc.Repaginate
    On Error GoTo 0
End Sub

Public Function PageCount(ByVal doc As Object) As Long
    On Error GoTo Unknown
    PageCount = doc.ComputeStatistics(WD_STATISTIC_PAGES)
    Exit Function
Unknown:
    PageCount = 0
End Function

Private Function RowStartPage(ByVal rw As Object) As Long
    RowStartPage = modBookmarkMapper.PageOfRangeStart(rw.Range)
End Function

Private Function RowEndPage(ByVal rw As Object) As Long
    RowEndPage = modBookmarkMapper.PageOfRangeEnd(rw.Range)
End Function

'------------------------------------------------------------------------------
' Bind or release a whole row in ONE call.
'
' Range.ParagraphFormat writes through to every paragraph the range covers, so
' this is a single COM operation whatever the row contains. The loop-over-
' paragraphs version of the same thing is one round trip per bullet, which on a
' seven-category document is dozens of them per pass, per correction attempt.
'------------------------------------------------------------------------------
Private Sub SetRowKeepWithNext(ByVal rw As Object, ByVal bind As Boolean)
    On Error Resume Next
    rw.Range.ParagraphFormat.KeepWithNext = bind
    On Error GoTo 0
End Sub

Private Sub ClearRowBreaks(ByVal rw As Object)
    On Error Resume Next
    rw.Range.ParagraphFormat.KeepWithNext = False
    rw.Range.ParagraphFormat.PageBreakBefore = False
    On Error GoTo 0
End Sub

'==============================================================================
' RULE 1 - content rows are sized to their content and may continue
'==============================================================================
Private Sub RelaxContentRows(ByVal doc As Object)
    Dim tableCount As Long, t As Long, tb As Object
    Dim rowCount As Long, i As Long, rw As Object

    ' Document.Tables lists only TOP-LEVEL tables. A table nested inside a cell -
    ' the signature grid inside the consent block, for instance - is deliberately
    ' not reached here, because its rows are governed by the row that contains it.
    tableCount = doc.Tables.Count
    For t = 1 To tableCount
        Set tb = doc.Tables(t)
        rowCount = tb.Rows.Count
        For i = 1 To rowCount
            Set rw = tb.Rows(i)
            If RowHasList(rw) Then
                rw.AllowBreakAcrossPages = True
                rw.HeightRule = WD_ROW_HEIGHT_AUTO
            End If
        Next i
    Next t
End Sub

Private Function RowHasList(ByVal rw As Object) As Boolean
    On Error GoTo No
    ' One question of the row's whole range rather than one per cell.
    RowHasList = (rw.Range.ListFormat.listType <> WD_LIST_NO_NUMBERING)
    Exit Function
No:
    RowHasList = False
End Function

'==============================================================================
' RULE 2 - anchor block may flow, overflow travels whole
'==============================================================================
Private Sub ApplyGridRowPolicy(ByVal doc As Object, ByVal grid As Object, ByVal baseGridRows As Long)
    Dim anchorRows As Long
    anchorRows = baseGridRows
    If anchorRows <= 0 Then anchorRows = grid.Rows.Count      ' unknown: treat all as anchor

    Dim rowCount As Long, i As Long, rw As Object
    rowCount = grid.Rows.Count
    For i = 1 To rowCount
        Set rw = grid.Rows(i)
        ClearRowBreaks rw
        rw.AllowBreakAcrossPages = (i <= anchorRows)
        rw.HeightRule = WD_ROW_HEIGHT_AUTO
    Next i
End Sub

'==============================================================================
' RULE 3 - a heading is never stranded from its content
'
' Only rows that are ALLOWED to break can fail this way, so only the anchor
' block is examined. The cure is to make the offending row indivisible: heading
' and bullets then travel down together to the next page. KeepWithNext is not
' used, for the reason given in the header comment.
'
' Re-measured after every correction, because making one row indivisible pushes
' the rows below it. A row already made indivisible is skipped, so each pass
' strictly reduces the number of candidates and the loop terminates.
'==============================================================================
Private Sub EnforceHeadingWithContent(ByVal doc As Object, ByVal grid As Object, _
                                      ByVal baseGridRows As Long, ByVal result As clsGenerationResult)
    Dim anchorRows As Long
    anchorRows = baseGridRows
    If anchorRows <= 0 Then anchorRows = grid.Rows.Count
    If anchorRows > grid.Rows.Count Then anchorRows = grid.Rows.Count

    Dim minLead As Long
    minLead = modConfig.MinLeadParagraphs

    ' Which cells of a row are slots is a property of the GRID, not of any one
    ' row - every row has the same shape. Reading it once instead of once per row
    ' per pass removes a paragraph-style lookup per cell per iteration.
    Dim slots As Variant
    slots = modCategoryEngine.SlotCellIndices(grid.Rows(1))

    Dim pass As Long, changed As Boolean
    Do
        changed = False
        pass = pass + 1
        Repaginate doc

        Dim i As Long, rw As Object, s As Long, cellIdx As Long
        For i = 1 To anchorRows
            Set rw = grid.Rows(i)
            If rw.AllowBreakAcrossPages Then
                For s = LBound(slots) To UBound(slots)
                    cellIdx = CLng(slots(s))
                    If cellIdx <= rw.Cells.Count Then
                        If HeadingIsStranded(rw.Cells(cellIdx), minLead) Then
                            grid.Rows(i).AllowBreakAcrossPages = False
                            result.AddNote "Pagination: grid row " & i & " made indivisible so a " & _
                                           "category heading stays with its bullets."
                            changed = True
                            Exit For
                        End If
                    End If
                Next s
            End If
            If changed Then Exit For
        Next i
    Loop While changed And pass < MAX_CORRECTION_PASSES
End Sub

'------------------------------------------------------------------------------
' True when a category's heading and the opening group of its own paragraphs
' have landed on different pages.
'
' "Opening group" is MinLeadParagraphs - the heading plus the first bullets. A
' heading alone at the foot of a page is the defect; a heading with two bullets
' under it and the rest overleaf is the intended, approved split.
'
' A cell with fewer than two paragraphs is a spacer or an unused slot and can
' never fail.
'------------------------------------------------------------------------------
Private Function HeadingIsStranded(ByVal cel As Object, ByVal minLead As Long) As Boolean
    On Error GoTo NotStranded

    Dim total As Long
    total = cel.Range.Paragraphs.Count
    If total < 2 Then Exit Function

    Dim lead As Long
    lead = minLead
    If lead > total Then lead = total

    Dim firstPage As Long, leadPage As Long
    firstPage = modBookmarkMapper.PageOfRangeStart(cel.Range.Paragraphs(1).Range)
    leadPage = modBookmarkMapper.PageOfRangeStart(cel.Range.Paragraphs(lead).Range)

    HeadingIsStranded = (firstPage <> leadPage)
    Exit Function
NotStranded:
    HeadingIsStranded = False
End Function

'==============================================================================
' RULE 4 - release a row that is taller than a page
'
' A row holding more content than a whole page cannot travel whole however it is
' marked. Word moves it to a fresh page, discovers it still does not fit, and
' splits it anyway - having already thrown away everything that could have gone
' on the page above. Left alone this produces a run of half-empty pages.
'
' Such a row is recognised by MEASUREMENT, not by counting bullets: after being
' told to travel whole it STILL starts on one page and ends on another. Only
' those rows are released, so ordinary categories keep the clean break between
' categories that the layout asks for.
'==============================================================================
Private Sub ReleaseOversizedRows(ByVal doc As Object, ByVal grid As Object, ByVal result As clsGenerationResult)
    Dim pass As Long, changed As Boolean
    Do
        changed = False
        pass = pass + 1
        Repaginate doc

        Dim rowCount As Long, i As Long, rw As Object
        rowCount = grid.Rows.Count
        For i = 1 To rowCount
            Set rw = grid.Rows(i)
            If Not rw.AllowBreakAcrossPages Then
                If RowEndPage(rw) > RowStartPage(rw) Then
                    grid.Rows(i).AllowBreakAcrossPages = True
                    result.AddNote "Pagination: grid row " & i & " is taller than a page and was " & _
                                   "released to break, to avoid wasting the page above it."
                    changed = True
                    Exit For
                End If
            End If
        Next i
    Loop While changed And pass < MAX_CORRECTION_PASSES
End Sub

'==============================================================================
' RULE 5 - overflow begins after the anchor block
'
' Applied only when the measurement shows it is needed. If the content has
' already carried the first overflow row past the anchor block's page there is
' nothing to do, and forcing a break anyway would push it one page FURTHER and
' open a hole. This is the difference between "set a page break" and "ensure a
' page boundary".
'==============================================================================
Private Sub ForceOverflowToNextPage(ByVal doc As Object, ByVal grid As Object, _
                                    ByVal baseGridRows As Long, ByVal result As clsGenerationResult)
    On Error GoTo Done
    If baseGridRows <= 0 Then Exit Sub
    If grid.Rows.Count <= baseGridRows Then Exit Sub          ' nothing overflows

    Repaginate doc

    Dim anchorPage As Long, overflowPage As Long
    anchorPage = RowStartPage(grid.Rows(1))
    overflowPage = RowStartPage(grid.Rows(baseGridRows + 1))

    result.AddNote "Pagination: anchor block starts on page " & anchorPage & _
                   ", first overflow row (grid row " & (baseGridRows + 1) & ") starts on page " & _
                   overflowPage & "."

    If overflowPage <= anchorPage Then
        grid.Rows(baseGridRows + 1).Range.ParagraphFormat.PageBreakBefore = True
        mEngineBreakRows.Add baseGridRows + 1
        result.AddNote "Pagination: overflow categories moved to a new page (grid row " & _
                       (baseGridRows + 1) & ")."
    End If
Done:
End Sub

'==============================================================================
' RULE 6 - the disclaimer stays with the responsibilities
'
' The disclaimer closes the responsibilities section. Because the profile
' section opens on a page of its own, a disclaimer pushed past the end of the
' last category would sit alone on an otherwise empty page.
'
' Corrected only when it actually happens. Binding the preceding row to the
' disclaimer carries the two together - and, per the Word constraint above, also
' stops that row splitting. That is the right trade HERE and the wrong one
' everywhere else, which is precisely why it is applied on a measurement rather
' than by default.
'==============================================================================
Private Sub EnforceDisclaimerWithContent(ByVal doc As Object, ByVal result As clsGenerationResult)
    On Error GoTo Done
    If Not doc.Bookmarks.Exists(modConfig.BM_DISCLAIMER) Then Exit Sub

    Dim grid As Object
    Set grid = modCategoryEngine.GridTable(doc)
    If grid Is Nothing Then Exit Sub

    Repaginate doc

    Dim discRange As Object
    Set discRange = doc.Bookmarks(modConfig.BM_DISCLAIMER).Range

    Dim lastRow As Object
    Set lastRow = grid.Rows(grid.Rows.Count)

    Dim discPage As Long, gridEndPage As Long
    discPage = modBookmarkMapper.PageOfRangeStart(discRange)
    gridEndPage = RowEndPage(lastRow)

    If discPage > gridEndPage And discPage > 0 And gridEndPage > 0 Then
        SetRowKeepWithNext lastRow, True
        result.AddNote "Pagination: last grid row bound to the disclaimer so it is not left alone " & _
                       "on a page."
    End If
Done:
End Sub

'==============================================================================
' RULE 7 - the closing block travels as coherent units
'
' Everything after the last table that carries a list is the consent and
' approval material. Each of those tables is kept whole, so an approval heading
' can never be separated from its Name / Signature / Date rows, while a break
' BETWEEN the two tables is still allowed - which is what stops the rule from
' forcing the whole block onto a page of its own.
'==============================================================================
Private Sub BindClosingBlock(ByVal doc As Object)
    Dim tableCount As Long, t As Long, lastContent As Long
    tableCount = doc.Tables.Count
    If tableCount = 0 Then Exit Sub

    For t = 1 To tableCount
        If TableHasList(doc.Tables(t)) Then lastContent = t
    Next t

    Dim tb As Object, rowCount As Long, i As Long, rw As Object
    For t = lastContent + 1 To tableCount
        Set tb = doc.Tables(t)
        rowCount = tb.Rows.Count
        For i = 1 To rowCount
            Set rw = tb.Rows(i)
            rw.AllowBreakAcrossPages = False
            ' Bind every row to the one after it; the LAST row of each table is
            ' left free, which is the seam the layout is allowed to break at.
            SetRowKeepWithNext rw, (i < rowCount)
        Next i
    Next t
End Sub

Private Function TableHasList(ByVal tb As Object) As Boolean
    On Error GoTo No
    TableHasList = (tb.Range.ListFormat.listType <> WD_LIST_NO_NUMBERING)
    Exit Function
No:
    TableHasList = False
End Function

'==============================================================================
' HOUSEKEEPING - trailing empty paragraphs
'
' A document that ends with empty paragraphs can spill them onto a page of their
' own, which prints as a blank sheet. They are removed by deleting the paragraph
' MARK in front of them: Word will not let the final paragraph mark of a
' document be deleted, so the deletion is aimed one character earlier.
'
' The sweep stops at a table. Word requires a paragraph after a table that ends
' a document, and deleting it corrupts the layout.
'==============================================================================
Private Sub TrimTrailingEmptyParagraphs(ByVal doc As Object)
    On Error GoTo Done
    Dim guard As Long
    Do
        guard = guard + 1
        If guard > MAX_CORRECTION_PASSES Then Exit Do

        Dim n As Long
        n = doc.Paragraphs.Count
        If n < 2 Then Exit Do

        Dim lastPara As Object
        Set lastPara = doc.Paragraphs(n)
        If lastPara.Range.Information(WD_WITHIN_TABLE) Then Exit Do
        If Not IsBlankParagraph(lastPara) Then Exit Do

        Dim prevPara As Object
        Set prevPara = doc.Paragraphs(n - 1)
        If prevPara.Range.Information(WD_WITHIN_TABLE) Then Exit Do

        ' Remove the paragraph mark that ends paragraph n-1, merging the empty
        ' final paragraph into it.
        doc.Range(prevPara.Range.End - 1, prevPara.Range.End).Delete
    Loop
Done:
End Sub

Private Function IsBlankParagraph(ByVal para As Object) As Boolean
    Dim t As String
    t = para.Range.Text
    t = Replace(t, vbCr, "")
    t = Replace(t, Chr$(7), "")          ' end-of-cell / end-of-row marker
    t = Replace(t, Chr$(12), "")         ' page break character
    t = Replace(t, vbTab, "")
    IsBlankParagraph = (Len(Trim$(t)) = 0)
End Function

'==============================================================================
' AUDIT - blank pages
'
' A page with no text on it at all. The sweep walks the document's paragraphs
' ONCE, records which pages carry visible text, and compares that against the
' page count. Headers and footers are not part of Document.Paragraphs, so a page
' carrying only the page number is correctly seen as blank.
'
' The only correction attempted is to withdraw a page break THIS ENGINE
' inserted. A blank page arising from the template's own structure is reported
' rather than silently overruled: the tool does not get to redesign the document
' behind the designer's back, and a note in the log is how that decision becomes
' visible instead of mysterious.
'==============================================================================
Private Sub SweepBlankPages(ByVal doc As Object, ByVal result As clsGenerationResult)
    On Error GoTo Done

    Dim pass As Long
    Do
        pass = pass + 1
        Repaginate doc

        Dim blank As Long
        blank = FirstBlankPage(doc)
        If blank = 0 Then Exit Do

        If Not WithdrawEngineBreak(doc, blank, result) Then
            result.AddNote "Pagination: page " & blank & " has no body text. It comes from the " & _
                           "template's own structure, not from a break this engine added, so it " & _
                           "has been left alone - check the template."
            Exit Do
        End If
    Loop While pass < MAX_CORRECTION_PASSES
Done:
End Sub

'------------------------------------------------------------------------------
' Ask the question PER PAGE, not per paragraph.
'
' The obvious implementation walks every paragraph and asks which page it is on.
' That is one Information() call per paragraph, each of which makes Word consult
' the layout - about 120 of them on a three-page job description, and it was
' measured as the single most expensive thing the engine did.
'
' Asking instead for the character position where each page STARTS costs one
' call per page: four, not a hundred and twenty. The text between two such
' positions is that page's content, and it comes back as a single string.
'
' Document.GoTo needs the bracket syntax - GoTo is a VBA keyword, so
' "doc.GoTo(...)" will not parse. The two constants it needs are declared at the
' top of the module with the others: VBA allows module-level declarations only
' above the first procedure, and one written here instead produces
' "Only comments may appear after End Sub, End Function, or End Property".
'------------------------------------------------------------------------------
Private Function FirstBlankPage(ByVal doc As Object) As Long
    Dim total As Long
    total = PageCount(doc)
    If total <= 1 Then Exit Function

    Dim p As Long, startPos As Long, endPos As Long
    For p = 1 To total
        startPos = PageStartPosition(doc, p)
        If startPos < 0 Then Exit Function          ' cannot measure; report nothing

        If p < total Then
            endPos = PageStartPosition(doc, p + 1)
            If endPos < 0 Then Exit Function
        Else
            endPos = doc.Content.End
        End If

        If endPos <= startPos Then
            FirstBlankPage = p
            Exit Function
        End If

        If Not RangeHasVisibleText(doc.Range(startPos, endPos)) Then
            FirstBlankPage = p
            Exit Function
        End If
    Next p
End Function

' The character position at which a page begins, or -1 if Word will not say.
Private Function PageStartPosition(ByVal doc As Object, ByVal pageNumber As Long) As Long
    On Error GoTo Unknown
    PageStartPosition = doc.[GoTo](WD_GOTO_PAGE, WD_GOTO_ABSOLUTE, pageNumber).Start
    Exit Function
Unknown:
    PageStartPosition = -1
End Function

Private Function RangeHasVisibleText(ByVal rng As Object) As Boolean
    Dim t As String
    t = rng.Text
    If Len(t) = 0 Then Exit Function

    t = Replace(t, vbCr, "")
    t = Replace(t, vbLf, "")
    t = Replace(t, Chr$(7), "")           ' end-of-cell / end-of-row
    t = Replace(t, Chr$(12), "")          ' page break
    t = Replace(t, vbTab, "")
    t = Replace(t, ChrW$(160), "")        ' non-breaking space
    RangeHasVisibleText = (Len(Trim$(t)) > 0)
End Function

'------------------------------------------------------------------------------
' Undo one of our own page breaks if it is what emptied the page. Returns True
' when something was changed, so the caller knows to re-measure.
'------------------------------------------------------------------------------
Private Function WithdrawEngineBreak(ByVal doc As Object, ByVal blankPage As Long, _
                                     ByVal result As clsGenerationResult) As Boolean
    If mEngineBreakRows Is Nothing Then Exit Function
    If mEngineBreakRows.Count = 0 Then Exit Function

    Dim grid As Object
    Set grid = modCategoryEngine.GridTable(doc)
    If grid Is Nothing Then Exit Function

    Dim k As Long, rowIdx As Long, rw As Object
    For k = mEngineBreakRows.Count To 1 Step -1
        rowIdx = CLng(mEngineBreakRows(k))
        If rowIdx <= grid.Rows.Count Then
            Set rw = grid.Rows(rowIdx)
            ' The break is the culprit when the row it precedes starts on the page
            ' AFTER the blank one.
            If RowStartPage(rw) = blankPage + 1 Then
                rw.Range.ParagraphFormat.PageBreakBefore = False
                mEngineBreakRows.Remove k
                result.AddNote "Pagination: withdrew the overflow page break at grid row " & rowIdx & _
                               " because it left page " & blankPage & " empty."
                WithdrawEngineBreak = True
                Exit Function
            End If
        End If
    Next k
End Function
