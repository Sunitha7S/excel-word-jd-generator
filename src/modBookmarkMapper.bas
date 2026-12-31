Attribute VB_Name = "modBookmarkMapper"
'==============================================================================
' modBookmarkMapper - putting data into named places in a Word document.
'
' WHAT A BOOKMARK ACTUALLY IS
'   Not a marker and not a placeholder: a bookmark is a NAMED RANGE. It holds a
'   start and an end character position in the document's text stream, under a
'   name. "Fill in bmTitle" therefore means "replace the text between those two
'   positions", and everything that makes bookmark automation awkward follows
'   from that one fact:
'
'   1. Replacing the text of a range normally DELETES the bookmark, because the
'      characters it was defined over no longer exist. Every write here re-adds
'      the bookmark over the new text. Without that, generating a field twice -
'      or a later routine looking the bookmark up again - fails silently.
'
'   2. A bookmark that includes its paragraph mark will eat that paragraph when
'      it is overwritten, merging two paragraphs into one and taking the second
'      one's formatting with it. The template deliberately defines every
'      bookmark over the text INSIDE a paragraph, never over the mark itself.
'
'   3. An EMPTY bookmark (start = end) is a legal but fragile thing: some edits
'      collapse it out of existence. The template therefore ships placeholder
'      text - "<Job Title>" and so on - inside every bookmark, so every range
'      this module writes to is a real, non-empty span.
'
' WHY BOOKMARKS RATHER THAN FIND-AND-REPLACE
'   Find-and-replace matches text. If a job title happens to contain the word a
'   later replacement is looking for, the document quietly corrupts itself.
'   Bookmarks address a LOCATION, so the data can say anything at all.
'==============================================================================
Option Explicit

' VBA requires every module-level declaration to appear ABOVE the first
' procedure. A Const or a module variable written next to the routine that uses
' it - which reads better - is a compile error, and the symptom Excel reports is
' "the macro may not be available in this workbook", which sends you looking at
' macro security instead of at the code.
Private Const WD_CHARACTER As Long = 1

' Which page a range begins on. wdActiveEndPageNumber (3) is the only reliable
' way to ask: Word computes it from the current layout, which means the answer
' is a MEASUREMENT of the laid-out document and not a guess.
Public Const WD_ACTIVE_END_PAGE As Long = 3

Private Const WD_LIST_NO_NUMBERING    As Long = 0
Private Const WD_LIST_APPLY_TO_WHOLE  As Long = 0
Private Const WD_WORD10_LIST_BEHAVIOR As Long = 2

' The template's own bullet list, captured per document. See ApplyBulletStyle.
Private mBulletPrototype As Object
Private mPrototypeUsed   As Boolean

'------------------------------------------------------------------------------
' Replace the contents of a bookmark with a single line of text.
' Returns False when the bookmark is absent - the caller decides whether that
' matters (modValidation has already refused the fatal cases).
'------------------------------------------------------------------------------
Public Function WriteText(ByVal doc As Object, ByVal bookmarkName As String, ByVal value As String) As Boolean
    If Not doc.Bookmarks.Exists(bookmarkName) Then Exit Function

    Dim rng As Object
    Set rng = doc.Bookmarks(bookmarkName).Range

    ' Assigning .Text to a range replaces its content in one operation. Doing it
    ' by Delete-then-InsertAfter would be two COM calls and would drop the
    ' character formatting of the placeholder.
    rng.Text = value

    ' rng now spans the new text; re-establish the name over it.
    doc.Bookmarks.Add bookmarkName, rng
    WriteText = True
End Function

'------------------------------------------------------------------------------
' Replace the contents of a bookmark with a bulleted list, one paragraph per
' line.
'
' The template's placeholder paragraph already carries the bullet style, so the
' paragraphs created by the carriage returns inherit it. The style is
' nevertheless re-applied to the whole block afterwards: inheritance is a Word
' behaviour we are relying on rather than commanding, and one extra assignment
' over an already-selected range is far cheaper than a document that renders
' differently depending on what the author typed.
'
' An EMPTY list is the interesting case. Writing "" leaves the placeholder
' paragraph in place, still bulleted - which renders as a lone bullet with
' nothing after it. That is the "stray bullet" defect, and it is prevented here
' by demoting the empty paragraph to the body style and stripping its numbering.
'------------------------------------------------------------------------------
Public Function WriteBulletList(ByVal doc As Object, ByVal bookmarkName As String, _
                                ByRef lines() As String) As Boolean
    If Not doc.Bookmarks.Exists(bookmarkName) Then Exit Function

    Dim rng As Object
    Set rng = doc.Bookmarks(bookmarkName).Range

    If modTextUtils.LineCount(lines) = 0 Then
        rng.Text = ""
        Set rng = doc.Bookmarks(bookmarkName).Range          ' may have collapsed
        ClearListFormatting rng
        ApplyStyle doc, rng, modConfig.STYLE_BODY
        doc.Bookmarks.Add bookmarkName, rng
        WriteBulletList = True
        Exit Function
    End If

    rng.Text = modTextUtils.JoinParagraphs(lines)
    ApplyBulletStyle doc, rng
    doc.Bookmarks.Add bookmarkName, rng
    WriteBulletList = True
End Function

'------------------------------------------------------------------------------
' BULLETS: style first, list template as a safety net.
'
' In the template, the "JD Bullet" paragraph style is LINKED to a list template
' (ListLevel.LinkedStyle). Applying the style therefore applies the bullet glyph,
' the indent and the tab stop in one assignment, and the appearance of a bullet
' is a property of the design file rather than of this code - which is the whole
' point of using styles.
'
' The safety net exists because that link is a property of the .docx, and a
' template edited by hand in Word can lose it - "Clear Formatting" on a bulleted
' paragraph is enough. If the styled range comes back reporting no list, the
' prototype list template captured from the template when the document was
' opened is applied directly. The document then still renders correctly, and the
' fact that the template needs attention is recorded rather than hidden.
'------------------------------------------------------------------------------
Public Sub InitBulletPrototype(ByVal doc As Object)
    Set mBulletPrototype = Nothing
    mPrototypeUsed = False

    ' Captured from the template's own first profile bullet, before anything has
    ' been written over it.
    On Error Resume Next
    If doc.Bookmarks.Exists(modConfig.BM_QUALS) Then
        Set mBulletPrototype = doc.Bookmarks(modConfig.BM_QUALS).Range.ListFormat.ListTemplate
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Public Function BulletPrototypeWasNeeded() As Boolean
    BulletPrototypeWasNeeded = mPrototypeUsed
End Function

Public Sub ApplyBulletStyle(ByVal doc As Object, ByVal rng As Object)
    ApplyStyle doc, rng, modConfig.STYLE_BULLET

    On Error Resume Next
    Dim listType As Long
    listType = rng.ListFormat.listType
    If Err.Number = 0 And listType = WD_LIST_NO_NUMBERING Then
        If Not mBulletPrototype Is Nothing Then
            rng.ListFormat.ApplyListTemplateWithLevel mBulletPrototype, False, _
                                                      WD_LIST_APPLY_TO_WHOLE, WD_WORD10_LIST_BEHAVIOR
            mPrototypeUsed = True
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------
' Apply a paragraph style by name to every paragraph in a range, in ONE call.
'
' Assigning Range.Style is a single COM operation regardless of how many
' paragraphs the range covers; looping over Paragraphs and assigning each one is
' the same result at n times the cost. An unknown style name raises, which is
' trapped: the document keeps its inherited formatting and the run continues.
'
' The style is looked up as an OBJECT rather than passed as a string because a
' string is matched against the LOCALISED style name. On a German Word,
' assigning the string "Normal" fails while the style object does not, so this
' also works on a German Word install, not only an English one.
'------------------------------------------------------------------------------
Public Sub ApplyStyle(ByVal doc As Object, ByVal rng As Object, ByVal styleName As String)
    On Error Resume Next
    Dim st As Object
    Set st = doc.styles(styleName)
    If Err.Number = 0 And Not (st Is Nothing) Then
        rng.style = st
    End If
    Err.Clear
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------
' Strip list numbering AND the indents the list left behind. Removing the
' numbers alone leaves the paragraph hanging at the bullet's text position,
' which reads as a mysteriously indented empty line.
'------------------------------------------------------------------------------
Public Sub ClearListFormatting(ByVal rng As Object)
    On Error Resume Next
    rng.ListFormat.RemoveNumbers
    rng.ParagraphFormat.LeftIndent = 0
    rng.ParagraphFormat.FirstLineIndent = 0
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------
' The range covering a table cell's content WITHOUT its end-of-cell marker.
'
' This is the single most important piece of Word trivia in the project. Every
' cell's range ends with a control character (0x07) that both terminates the
' last paragraph and marks the end of the cell. It cannot be deleted. Assigning
' text over a range that includes it either fails or destroys the cell, and
' copying a range that includes it into another cell leaves the destination one
' paragraph LONGER than the source - which is how cloned rows silently acquire
' an extra empty paragraph and shift every paragraph index after it.
'
' Subtracting one character from the end sidesteps all of it.
'------------------------------------------------------------------------------
Public Function CellContentRange(ByVal doc As Object, ByVal cel As Object) As Object
    Set CellContentRange = doc.Range(cel.Range.Start, cel.Range.End - 1)
End Function

'------------------------------------------------------------------------------
' Which page a range begins on.
'
' Information(wdActiveEndPageNumber) reports the page of the range's ACTIVE END.
' Taking .Characters.First forces the question to be about where the range
' STARTS rather than where it happens to finish - the distinction that makes
' "does this row span a page boundary?" answerable at all.
'------------------------------------------------------------------------------
Public Function PageOfRangeStart(ByVal rng As Object) As Long
    On Error GoTo Unknown
    PageOfRangeStart = rng.Characters.First.Information(WD_ACTIVE_END_PAGE)
    Exit Function
Unknown:
    PageOfRangeStart = 0
End Function

Public Function PageOfRangeEnd(ByVal rng As Object) As Long
    On Error GoTo Unknown
    PageOfRangeEnd = rng.Characters.Last.Information(WD_ACTIVE_END_PAGE)
    Exit Function
Unknown:
    PageOfRangeEnd = 0
End Function
