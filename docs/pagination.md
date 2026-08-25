# The pagination engine

## The problem

A job description is not a fixed-length form. Two categories or fourteen, one
bullet each or twelve, a role summary of one line or of eight — the document has
to look deliberate in every case.

Left to itself, Word will:

- break a category heading away from the bullets underneath it, so a page ends
  with a title and nothing else;
- strand the disclaimer alone on a page, because the profile section that follows
  it opens a new page;
- split a signature block down the middle, so somebody signs a sheet that does
  not say what they are agreeing to;
- push a row that is taller than a page onto a fresh page, discover it still does
  not fit, split it anyway — and waste everything that could have gone on the
  page above.

None of it is visible until somebody prints the document.

---

## The approach: measure, do not predict

Every rule is expressed as a **question about the laid-out document** —

> *which page does this row start on?*
> *are this heading and its first bullets on the same page?*

— and a correction applied **only when the answer is wrong**.

Nothing estimates a height in points. Nothing counts bullets to guess at a page.
Nothing asks what job level is being built.

**There is not one `If Level = "L13"` in the engine, and not one hardcoded page
number.**

That matters because the alternative does not survive contact with real data. A
rule tuned to make one level look right is a rule that will make the next one
look wrong the first time somebody adds a bullet. Measurement is not a
refinement here; it is the only thing that generalises.

### The one structural fact

How many rows the template's grid **ships**. The category engine reads it before
it clones anything and writes it onto the document as a variable:

```vba
mDoc.Variables("JD_BaseGridRows") = 2
```

Those rows are the **anchor block**. Rows the engine added are **overflow**.
Re-issue the design with three shipped rows instead of two and the behaviour
follows the design, with no code change.

---

## The Word constraint that shapes everything

> Inside a table, `KeepWithNext` on **any** paragraph of a row binds the **whole
> row** to the row below it, **and** makes that row unsplittable. It does not bind
> just that paragraph.

Verified empirically: a single one-paragraph lead group with a keep on it pushed
three category rows onto the next page.

So the obvious implementation of "keep a heading with its content" — put
`KeepWithNext` on the heading — actually welds two categories together and throws
both over the page. This is why:

- keeps are **cleared** from grid rows as the first thing the engine does;
- "heading with content" is solved with `AllowBreakAcrossPages` instead;
- the two rules that *do* use a keep apply it only where a measurement has proved
  a real failure.

---

## The rules, in order

The sequence is load-bearing: each measured rule reads a layout the previous one
produced.

### 0. Repaginate once, up front

Word lays out lazily; asking for a page number forces it. Doing it explicitly
once means the measurements below read a settled layout instead of each
triggering their own reflow.

### 1. Content rows are sized to their content and may continue

Every row that carries a list gets `AllowBreakAcrossPages = True` and
`HeightRule = wdRowHeightAuto`. This is what lets a long Qualifications block run
over a page boundary instead of being clipped. Grid rows are overridden next.

### 2. Policy: anchor rows may flow, overflow travels whole

```
anchor rows (1..baseGridRows)   AllowBreakAcrossPages = True
overflow rows (baseGridRows+1..) AllowBreakAcrossPages = False
```

Anchor rows are allowed to continue **at bullet level**, which guarantees they
*start* on the first responsibilities page even when a tall role summary squeezes
them. Overflow rows travel whole, so a later category is never cut in half.

Any `KeepWithNext` and `PageBreakBefore` the template carried is cleared here, for
the reason above.

### 3. Measured — a heading is never stranded

For every anchor row that is allowed to break: if paragraph 1 of a slot and
paragraph *MinLeadParagraphs* of the same slot are on different pages, the
heading has been separated from its opening bullets. The cure is to make that row
**indivisible**, so heading and bullets travel down together.

`MinLeadParagraphs` (default 3 — a heading plus two bullets) describes the
**design**, not any job level, so one value governs every level and every
category.

Re-measured after each correction, because making one row indivisible pushes the
rows below it. A row already made indivisible is skipped, so each pass strictly
reduces the candidates and the loop terminates.

### 4. Measured — release a row taller than a page

A row holding more content than a whole page cannot travel whole however it is
marked. Word moves it to a fresh page, finds it still does not fit, and splits it
anyway — having thrown away the page above. Left alone this produces a run of
half-empty pages; in one stress case it took a document from five pages to eight.

Such a row is recognised by **measurement, not by counting bullets**: after being
told to travel whole it *still* starts on one page and ends on another. Only
those rows are released, so ordinary categories keep the clean break between
categories that the layout asks for.

### 5. Measured — overflow begins after the anchor block

Applied only when the layout policy asks for it (`OverflowStartsNewPage`), and
only when the measurement shows it is needed:

```vba
If overflowPage <= anchorPage Then     ' still sharing the anchor block's page
    grid.Rows(baseGridRows + 1).Range.ParagraphFormat.PageBreakBefore = True
```

If the content has *already* carried the first overflow row past the anchor block
there is nothing to do, and forcing a break anyway would push it one page further
and open a hole. This is the difference between "set a page break" and "ensure a
page boundary".

Run **after** rules 3 and 4 because those move rows, and forcing a break against
a layout that is about to change costs a page.

The white space this leaves at the foot of the first page is deliberate: it is
headroom for adding bullets later without reflowing the document. Set
`OverflowStartsNewPage` to `FALSE` on the Settings sheet and responsibilities
flow continuously instead.

### 6. Measured — the disclaimer stays with the responsibilities

The disclaimer closes the responsibilities section. Because the profile section
opens a page of its own, a disclaimer pushed past the end of the last category
would sit alone above a page break.

Corrected only when it happens. Binding the preceding row to the disclaimer
carries the two together — and, per the constraint above, also stops that row
splitting. That is the right trade *here* and the wrong one everywhere else,
which is precisely why it is applied on a measurement rather than by default.

### 7. Structural — the closing block travels as coherent units

Everything after the last table that carries a list is the consent and approval
material. Each of those tables is kept whole, so an approval heading can never be
separated from its Name / Signature / Date rows — while a break **between** the
two tables is still allowed, which is what stops the rule forcing the whole block
onto a page of its own.

### 8. Housekeeping and audit

**Trailing empty paragraphs** are removed. A document that ends with them can
spill them onto a page of their own, which prints as a blank sheet. They are
removed by deleting the paragraph mark *in front of* them, because Word will not
let the final paragraph mark of a document be deleted. The sweep stops at a
table: Word requires a paragraph after a table that ends a document.

**The blank-page sweep** then asks, for each page, whether it carries any body
text. Headers and footers are not part of `Document.Paragraphs`, so a page
carrying only "Page 3 of 4" is correctly seen as blank.

The only correction attempted is to **withdraw a page break this engine
inserted**. A blank page arising from the template's own structure is *reported,
not removed*: the tool does not get to redesign the document behind the
designer's back, and a note in the log is how that decision becomes visible
instead of mysterious.

---

## Why the generic solution works

Three properties, and each one is what makes the next possible.

**1. Every input to a decision comes from the document, not from the code.**
Which table is the grid, how many slots a row carries, how many rows the design
ships, which page a row starts on. Change the template and the engine follows;
change the data and the measurements change with it. There is nothing to
re-tune because there is nothing tuned.

**2. Corrections are applied on evidence and re-measured.** A rule that fires
unconditionally is a rule that is wrong in some case you have not seen. Every
correction here is guarded by a measurement that proves the defect is present,
and followed by a re-measurement, because moving one row reflows the rest. The
loops are bounded, and each pass either changes something it will not change
again or stops.

**3. The rules describe the design, not the content.** "A heading shares a page
with its opening bullets." "A category after the anchor block is not cut in
half." "The disclaimer is not alone on a page." None of these mention a level, a
category count or a page number, so none of them can be invalidated by an author
adding a bullet.

---

## The one case that cannot be satisfied

When the first anchor rows **alone** hold more than a page of content — a stress
case with 10 very long bullets in each of the first two categories — a later
anchor row cannot start on page 1. The page is full. No arrangement of breaks
fixes it; the content simply does not fit.

The engine handles this correctly (it lets the block flow and does not waste a
page), and the test suite states the rule in the form that remains true:

> the anchor block is **contiguous** — each row begins on the page where the
> previous one ended — and it opens on page 1.

Real data is nowhere near this. The stress row exists so the boundary is
documented rather than discovered.

---

## What the log tells you

Every run records what the engine decided, whether or not it changed anything:

```
. Grid: 7 categories in 4 rows of 2 (template ships 2 rows).
. Pagination: anchor block 2 row(s), grid 4 row(s), overflow-starts-new-page=True
. Pagination: anchor block starts on page 1, first overflow row (grid row 3) starts on page 1.
. Pagination: overflow categories moved to a new page (grid row 3).
```

The unconditional lines are there deliberately. An engine that only reports when
it *acts* is one you cannot debug: "no note" then means both "nothing was wrong"
and "the rule never ran".

That is not hypothetical. During development the `bmCategoryGrid` bookmark was
being destroyed when the first slot cell was overwritten — a bookmark is a named
range, and replacing the text deletes it. The engine could not find the grid,
skipped every rule that applies to one, and produced documents that looked
entirely plausible, because Word's own defaults are not unreasonable. Nothing
failed. The always-on note is what made it visible; see
[word-com-primer.md](word-com-primer.md#3-bookmarks-are-named-ranges-and-writing-destroys-them).
