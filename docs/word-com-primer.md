# A working primer on the Word object model

Everything in this project that looks strange is strange because of something in
this document. It is written for the version of me that will come back to this
code in a year, and for anyone who has to change it.

---

## 1. The document is one long string of characters

Not a tree of objects. Word's main story is a single character stream, and
everything else — paragraphs, tables, bookmarks — is a *view* onto ranges of
that stream.

A **Range** is a pair of character positions, `Start` and `End`, plus the story
it belongs to. That is the whole of it. Once you believe that, most of Word
automation stops being surprising:

```vba
Set r = doc.Range(120, 180)     ' characters 120..180 of the main story
r.Text = "replacement"          ' the stream is spliced; every position after
                                ' 180 has just moved
```

The consequence you must hold in your head at all times: **any edit invalidates
every position you were holding.** This is why the code below re-resolves cells
and rows by index after a change instead of keeping object references across
one.

### Control characters that are not content

| Char | Where | Meaning |
|---|---|---|
| `Chr(13)` CR | end of every paragraph | the paragraph mark |
| `Chr(7)` BEL | end of every table cell, and of every row | end-of-cell / end-of-row marker |
| `Chr(12)` FF | anywhere | a manual page break |
| `Chr(11)` VT | inside a paragraph | a line break (Shift+Enter) — *not* a new paragraph |

`Range.Text` returns these. Anything that asks "is this empty?" has to strip
them first, which is what `modPaginationEngine.RangeHasVisibleText` does.

The distinction between CR and VT matters when writing: joining lines with
`vbCrLf` produces **one** paragraph containing line breaks, so a bulleted list
built that way shows a single bullet. `modTextUtils.WORD_PARAGRAPH` is a bare
`vbCr` for exactly this reason.

---

## 2. The end-of-cell marker

This is the single most useful piece of trivia in the project.

Every table cell's range **ends with the end-of-cell marker**, and that marker
cannot be deleted — it is what makes the cell a cell. Three consequences:

```vba
' WRONG: includes the marker
cell.Range.Text = "hello"

' RIGHT: the content, and only the content
Set r = doc.Range(cell.Range.Start, cell.Range.End - 1)
r.Text = "hello"
```

1. **Assigning over the marker** either fails or damages the cell.
2. **Copying `cell.Range.FormattedText` into another cell** carries the marker
   with it, so the destination ends up **one paragraph longer than the source**.
   Every paragraph index in the copy is then off by one. The visible symptom is
   subtle and misleading: a routine that writes "paragraph 1 is the heading, the
   rest are bullets" puts the heading into a stray empty paragraph and gives the
   bullet block the heading's un-bulleted formatting — so the cloned category
   renders *with no bullets at all*, and it looks like a styling bug.
3. **Deleting a cell's content range** (marker excluded) always leaves exactly
   one empty paragraph. That is a reliable, known state to write into, and it is
   what `modCategoryEngine.FillSlot` depends on.

`modBookmarkMapper.CellContentRange` exists so that no other code has to
remember any of this.

---

## 3. Bookmarks are named ranges, and writing destroys them

A bookmark is not a marker embedded in the text. It is a **name attached to a
range**. So:

```vba
Set r = doc.Bookmarks("bmTitle").Range
r.Text = "Chief Operating Officer"      ' the bookmark is now GONE
doc.Bookmarks.Add "bmTitle", r          ' put it back over the new text
```

Replacing the characters a bookmark was defined over deletes the bookmark. Every
write in `modBookmarkMapper` re-adds it.

This is not a theoretical concern. It produced a real bug in this project: the
`bmCategoryGrid` bookmark lives inside the first slot cell, `FillSlot` overwrote
that cell, and the bookmark vanished. The pagination engine then could not find
the grid, skipped every rule that applies to one, and produced documents that
looked plausible because Word's own defaults are not unreasonable. Nothing
failed. The engine simply did not run. `modCategoryEngine.RestoreGridBookmark`
is the fix, and the always-on diagnostic note in `modPaginationEngine.Apply` is
how it would be caught next time.

Two related rules the template obeys:

- **A bookmark must not include its paragraph mark.** If it does, overwriting it
  deletes the mark, merging two paragraphs and taking the second one's
  formatting with it.
- **Bookmarks are defined over placeholder text, never over an empty range.** An
  empty bookmark is legal but fragile; some edits collapse it out of existence.

### Why bookmarks rather than find-and-replace

Find-and-replace matches *text*. If a job title happens to contain a word a
later replacement is looking for, the document quietly corrupts itself. A
bookmark addresses a *location*, so the data can say anything at all.

---

## 4. Tables: rows, cells, and the grid that lies to you

```
Table
 └── Rows(1..n)
      └── Cells(1..m)        <- positional: what is actually in this row
Table.Cell(row, column)      <- the notional GRID
```

For a plain rectangular table these agree. **After any merge they do not.**
`Table.Cell(1, 4)` will raise *"the requested member of the collection does not
exist"* for a cell that is plainly visible on the page, because column 4 of the
grid no longer corresponds to a cell. `Rows.Item(r).Cells.Item(n)` is positional
and always agrees with what is there.

Two more table facts this project relies on:

- **`Document.Tables` lists only top-level tables.** A table nested inside a cell
  is not in it. That is convenient here — the pagination engine's "everything
  after the last content table" rule cannot accidentally reach into a nested
  table.
- **Two adjacent tables are one table.** If you insert a table at a point that
  directly follows another table, with no paragraph between them, Word *welds*
  the new rows onto the existing one. Nothing fails and nothing warns. This bit
  during template construction: four separate tables silently became two, and
  the failure surfaced hundreds of lines later as a cell-addressing error.
  `Build-Template.ps1` puts a four-point paragraph between consecutive tables to
  prevent it.

### Setting column widths

`Columns.Item(n).Width` raises *"Cannot access individual columns in this
collection because the table has mixed cell widths"* on any table that has, or
will have, a merged cell. Setting each cell's `PreferredWidth` in points is
unconditional. And a merge makes Word recompute the whole table's geometry, so
widths have to be **re-asserted after** it or the unmerged rows come out
misaligned.

---

## 5. Styles, and why the code never sets a font

A paragraph style carries font, size, colour, spacing, indents — and, if it is
linked to a list template, the bullet as well:

```powershell
$level.LinkedStyle = 'JD Bullet'    # in Build-Template.ps1
```

Once that link exists, `paragraph.Style = "JD Bullet"` gives the paragraph its
bullet glyph, indent and tab stop in one assignment. That is why
`modCategoryEngine` contains no font names, no sizes and no indents: **all
visual design lives in the .docx**, and a designer can change how a job
description looks without a developer.

Two practical notes:

- `Range.Style = <style object>` applies to **every paragraph in the range** in
  a single COM call. Looping over `Paragraphs` and assigning each is the same
  result at *n* times the cost.
- Prefer the style **object** over the style **name string**. A name is matched
  against the *localised* style name: assigning the string `"Normal"` fails on a
  German Word, while the object does not.

Styles are also used as *structural markers*. A grid cell is a category slot if
its first paragraph uses the category heading style. That is a deliberate mark
the template author applied; a cell number or a width is a coincidence that a
later design tweak can break.

---

## 6. Measuring the layout

```vba
page = rng.Characters.First.Information(wdActiveEndPageNumber)   ' 3
```

`Information(wdActiveEndPageNumber)` is the only reliable way to ask which page
something is on, and the answer is a **measurement of the laid-out document**,
not an estimate. Note that it reports the page of the range's *active end*;
`.Characters.First` forces the question to be about where the range starts.

Word lays out lazily, so the first such call triggers a repagination. Calling
`doc.Repaginate` once before a measuring pass is cheaper than having each
measurement trigger its own.

`Information()` is not free. Asking it once per paragraph over a whole document
was the most expensive thing this engine did; asking `Document.GoTo` for the
character position where each *page* starts costs one call per page instead of
one per paragraph. See [performance.md](performance.md).

`Document.GoTo` needs bracket syntax in VBA — `GoTo` is a keyword, so
`doc.GoTo(...)` will not parse. Write `doc.[GoTo](...)`.

---

## 7. Row-level pagination properties

| Property | Effect |
|---|---|
| `Row.AllowBreakAcrossPages` | may this row's content continue on the next page? |
| `Row.HeightRule = wdRowHeightAuto` | size the row to its content |
| `Paragraph.KeepWithNext` | keep this paragraph with the following one |
| `Paragraph.PageBreakBefore` | start a new page here |

**The one that will surprise you:** inside a table, `KeepWithNext` on *any*
paragraph of a row binds the **whole row** to the row below it *and* makes that
row unsplittable. It does not bind just that paragraph.

So the obvious implementation of "keep a heading with its content" — put
`KeepWithNext` on the heading — actually welds two categories together and
throws both onto the next page. Verified empirically. It is why the pagination
engine *clears* keeps from grid rows by default and applies them only where a
measurement proves a real failure. See [pagination.md](pagination.md).

`Range.ParagraphFormat.KeepWithNext = True` writes through to every paragraph
the range covers in one call, which is how the engine binds a row without
looping.

---

## 8. Running Word from outside

Three lessons, all of them expensive to learn.

**`CreateObject("Word.Application")` may not create anything.** Word publishes
itself in the running object table, so the call can hand back the instance the
user already has open. Quitting it then closes their documents without saving.
`modWordGenerator` records whether it *created* Word and only ever quits an
instance it owns; `build/Common.ps1` does the same by recording which process
ids appeared.

**`Quit()` does not always end the process.** A COM reference held by the caller
keeps it alive — invisible, holding file locks on everything it touched. The
next run then fails with a permission error that has nothing to do with
permissions. Release the reference, force a collection, and only then consider
the process.

**Never force-kill Word while a document is open.** Word remembers the file as
having caused a serious error, and the next open blocks on a recovery dialog —
which, if Word is hidden, nobody can see and nobody can dismiss. Close documents
first, always.

The same invisible-dialog problem applies to VBA itself: a project that does not
compile, or an unhandled runtime error, raises a modal dialog in a hidden Excel
and the automation hangs for ever. That is why every macro call in this project
runs in a child process with a timeout — see
[testing.md](testing.md#why-everything-runs-in-a-child-process).

---

## 9. VBA language traps met in this project

- **`Replace$` does not exist.** The `$` string variants cover `Left`, `Mid`,
  `Trim`, `Format`, `UCase` and friends, but not `Replace`. Using it is a
  compile error, and Excel reports it as *"the macro may not be available in
  this workbook"* — which sends you looking at macro security.
- **Module-level declarations must precede every procedure.** A `Const` written
  next to the routine that uses it reads better and does not compile.
- **`ReDim a(0 To -1)` is a runtime error, not an empty array.** Use
  `Split(vbNullString)`.
- **`Split("")` returns a zero-length array**, not an array containing one empty
  string. `UBound` is then `-1`.
- **`Line` is a keyword** (`Line Input #`). So is `Load`. Neither makes a safe
  identifier.
- **`.cls` files must have CRLF line endings.** `VBComponents.Import` parses the
  header to decide what kind of component to build; with LF it does not
  recognise it, silently imports the class as a *standard module*, and nothing
  compiles. Hence the `.gitattributes` entry, which is functional rather than
  cosmetic.
