# Performance

## How this was measured

The generator times itself. `clsGenerationResult` records a duration for each
phase of every document, and `modDiagnostics.AppendPerfRow` appends a row to
`output/logs/perf_log.csv`. The numbers below come from that file, not from a
stopwatch and not from an estimate.

**Method.** 16 demo documents, generated in one batch through the headless entry
point, on a Windows 11 laptop with Word and Excel 2016 (16.0). Medians across
the batch, because a batch has one outlier by design — the maximum-content stress
case.

**Caveats, stated plainly.**

- The clock is VBA's `Timer`, which has roughly 15 ms resolution. Phases are
  therefore reported to the nearest 10 ms and never to the nearest millisecond.
- This is a developer laptop, not a quiet benchmark machine. Absolute numbers
  moved by 30-50% between runs taken hours apart. **Only comparisons made
  back-to-back in the same session are trustworthy**, and the A/B below was run
  that way.
- Word's own layout work dominates. These figures say more about Word than about
  the VBA.

---

## Where the time goes

Per document, medians over the 16-document batch:

| Phase | Median | Min | Max | What it is |
|---|---:|---:|---:|---|
| `open` | 110 ms | 98 | 586 | opening the template read-only |
| `saveas` | 160 ms | 117 | 328 | Save As the output file |
| `fields` | 450 ms | 371 | 785 | writing 15 bookmarked fields |
| `grid` | 1,570 ms | 1,180 | 2,422 | growing/shrinking the grid and filling every category |
| `paginate` | 2,150 ms | 1,906 | 3,293 | the measured pagination pass |
| `save` | 140 ms | 121 | 332 | final save and close |
| **total** | **4,920 ms** | **4,055** | **6,891** | |

The maxima are all the same document — the maximum-content stress case, seven
categories of ten long bullets each. That is what the spread between median and
max is measuring: content, not variance.

**Pagination is about 45% of the cost, and it is unavoidable.** Every rule in the
engine is a question about the laid-out document, and every answer makes Word
repaginate. That is the price of correctness on content nobody has written yet —
the alternative, computing page positions from font metrics, is both far harder
and wrong the moment a style changes.

The whole batch of 16 documents takes **50-85 seconds**, depending on what else
the machine is doing, inside a test run that takes around 215 s end to end
including the document inspection pass. This spread is exactly why only
back-to-back comparisons are quoted as results.

---

## The optimisation that mattered: the blank-page audit

### The problem

The blank-page sweep has to know which pages carry body text. The obvious
implementation walks every paragraph and asks which page it is on:

```vba
For Each para In doc.Paragraphs
    If Not IsBlankParagraph(para) Then
        p = para.Range.Characters.First.Information(wdActiveEndPageNumber)
        seen(p) = True
    End If
Next para
```

That is **one layout query per paragraph** — roughly 120 of them on a three-page
job description, and around 400 on the longest stress case. Each one makes Word
consult its layout.

### The fix

Ask per **page** instead. `Document.GoTo` gives the character position where a
page begins; the text between two consecutive positions is that page's content,
and it comes back as a single string:

```vba
For p = 1 To total
    startPos = doc.[GoTo](wdGoToPage, wdGoToAbsolute, p).Start
    ...
    If Not RangeHasVisibleText(doc.Range(startPos, endPos)) Then ...
Next p
```

Four calls instead of a hundred and twenty. The cost stops scaling with the
length of the document and starts scaling with its page count.

*(`doc.GoTo` needs bracket syntax — `GoTo` is a VBA keyword.)*

### Measured, back-to-back

Both variants built and run in the same session, minutes apart, same machine,
same 16 documents. **A** = per-paragraph scan, **B** = per-page scan:

| | A (per paragraph) | B (per page) | change |
|---|---:|---:|---|
| `paginate`, median | 6,830 ms | 2,600 ms | **−62%** |
| `paginate`, worst case | 15,770 ms | 3,020 ms | **−81%** |
| `total`, median | 9,770 ms | 5,370 ms | **−45%** |
| whole batch of 16 | 167 s | 83 s | **2.0× faster** |

The worst case is the interesting column. Under A, the longest stress document
spent nearly sixteen seconds in pagination — the per-paragraph cost compounding
with the longest document. Under B it is indistinguishable from the others,
because the work now depends on a handful of pages rather than four hundred
paragraphs.

> These A/B figures were taken against an earlier, less dense revision of the
> template, when that stress case ran to five pages rather than four. They are
> quoted unchanged rather than re-scaled, because what makes them meaningful is
> that A and B were measured back to back against *the same* template — and the
> section above already says that absolute numbers from different sessions are
> not comparable. The current per-phase medians are in the table further up.

---

## The other optimisations

These were applied while the code was being written, so there is no honest
before-and-after measurement for them. Each is recorded with its reasoning rather
than with a number I did not take.

**One array read per spreadsheet row.** Every `.Cells(r, c).Value` is a COM round
trip out of the VBA host and into Excel. A job description has around thirty
fields; reading the row into a `Variant` array is one round trip instead of
thirty. `modExcelReader.ReadJob`.

**The level lookup is a dictionary, built once.** The obvious alternative,
`Columns.Find` per record, is a worksheet search per job — thirteen searches to
answer thirteen questions about the same small table. `modLevelConfig`.

**One Word instance per batch.** Starting Word costs far more than generating a
document: the first `open` in a batch is regularly 3-4× the median, and that is
Word warming up. `modWordGenerator` owns one session for the whole run.

**A whole category written in one text assignment.** Heading and every bullet go
in as a single string, with carriage returns creating the paragraphs; two style
assignments then cover paragraph 1 and paragraphs 2..n. A seven-category document
with eight bullets each is 7 writes and 14 style calls, against 56 and 56 done
one bullet at a time — and one reflow per category instead of one per bullet.
`modCategoryEngine.FillSlot`.

**`Range.ParagraphFormat` written once per row.** Assigning through a range
writes to every paragraph it covers in a single COM call. The loop-over-
paragraphs version is one round trip per bullet, per correction pass.
`modPaginationEngine.SetRowKeepWithNext`.

**Slot indices read once, not once per row per pass.** Which cells of a row are
category slots is a property of the grid, not of any one row.
`modPaginationEngine.EnforceHeadingWithContent`.

**One explicit repagination before each measuring pass.** Word lays out lazily,
so the first measurement triggers a reflow anyway; doing it deliberately once
means the rest of the pass reads a settled layout instead of each measurement
provoking its own.

**Screen updating off, alerts off, Excel calculation manual** for the duration of
a batch, all restored afterwards — including on the error path.

**Log lines buffered and written once.** Appending to a file per line would add a
file-system round trip to every step being measured, corrupting the measurement
it was supposed to record.

---

## What was deliberately not optimised

**The repagination passes themselves.** They are the mechanism, not overhead. A
correction that is not re-measured is a correction that might have broken
something below it.

**The correction loops.** They are bounded at 32 passes and in practice run once
or twice; the bound is a guard against a pathological document, not a tuning
parameter.

**Grid construction (1.5 s median).** It is the second-largest cost, and it is
already down to a few COM calls per category. Further reduction would mean
building the whole table's XML and injecting it, which trades every advantage the
object model gives — including the ability to ask where things landed.

---

## If it needed to be faster

The realistic next step is **parallelism**, not micro-optimisation. The measured
cost is dominated by per-document layout, which is embarrassingly parallel:
several Word instances, a document each. The obstacle is not throughput, it is
safe instance ownership — a script must never quit a Word it did not start, which
`build/Common.ps1` already models by recording which process ids appeared.

Four instances on a four-core machine would plausibly take the 16-document batch
from 83 seconds to around 25. That is a guess, clearly labelled as one, and it is
not in the repository because it is not needed: a few hundred documents overnight
is well within what the current implementation does comfortably.
