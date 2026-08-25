# Testing strategy

## What can and cannot be tested automatically

A generated job description has two kinds of property.

**Structural** — how many categories there are, whether they are numbered
correctly, which page the disclaimer landed on, whether the signature block is
split. These are facts about the document's object model. They can be measured
exactly, and they are.

**Visual** — whether the page *looks* deliberate. Whether the white space at the
foot of page one reads as headroom or as a mistake. Whether the two columns
balance. No object model answers these, and pretending otherwise would be worse
than admitting it.

So the suite is automated where automation is honest, and
[manual verification](#manual-verification) is a documented step with a
checklist, not an afterthought.

---

## The four stages

```
tests/Run-Tests.ps1
  │
  ├─ 1. UNIT      RunUnitTestsHeadless  in Excel        ~2 s      no Word
  ├─ 2. GENERATE  GenerateRange         in Excel        ~2 min    drives Word
  ├─ 3. MEASURE   Get-DocumentModel.ps1 in Word         ~40 s     writes JSON
  └─ 4. CHECK     tests/checks/*.ps1                    ~1 s      no Office
```

Each stage depends on the one before it, and each of the first three runs in a
**child process with a timeout**.

### 1. Unit tests — the pure layer

`tests/modUnitTests.bas` is imported into the workbook by the build. It covers
text normalisation, file naming, path resolution, the level lookup and the grid
arithmetic — the layer where the fiddly off-by-one mistakes live, and the only
part of the system that can be tested in milliseconds.

Two design points worth noting:

- Tests are **dispatched by name** through `Application.Run`, inside an error
  handler, *and* each test carries its own handler. VBA has no exceptions: an
  unhandled error does not fail a test, it stops the run — and in a hidden Excel
  it stops it behind a modal dialog nobody can see.
- The suite returns a **string**. It never shows a message box, which is what
  lets the same code serve the worksheet button and the automated runner.

Current state: **51 assertions, all passing.**

### 2. Generation

Every data row on the demo sheet is turned into a document, through the same
headless entry point (`GenerateRange`) that any external caller would use.

The workbook is closed **without saving**, so a test run does not dirty the file
that is committed to the repository.

### 3. Measurement

`tests/Get-DocumentModel.ps1` opens each generated document and records what is
actually in it, as JSON. It **judges nothing**:

| Recorded | Why |
|---|---|
| page count, and which pages carry body text | blank-page detection |
| every grid row: start page, end page, whether it may break | the pagination rules |
| every slot: heading text, heading page, lead page, bullet count | numbering, stranded headings |
| disclaimer text and page | orphan detection |
| profile block item counts and pages | missing content |
| approval table row pages | split signature block |
| first body table page, header story text | branding on page one only |
| leftover `<Placeholder>` strings | fields the generator failed to fill |

Splitting measurement from judgement buys three things: the checks run in a
second and can be iterated on without Word; a failure can be investigated after
the fact because the model file is still there; and a check cannot accidentally
depend on Word behaving a particular way at the moment it runs.

```powershell
# iterate on a check against the saved model - no Office at all
.\tests\Run-Tests.ps1 -SkipMeasure
```

### 4. Checks

Each file in `tests/checks/` defines one `Check-*` function taking the models and
a context object, and **returning** result records. It prints nothing and decides
nothing about reporting — a check that wrote to the console could not be reused,
and one that threw would take the rest of the suite with it.

| File | What it asserts |
|---|---|
| `test_level_counts.ps1` | the rendered category count matches the Level Config sheet; the grid has exactly `ceiling(categories / slots per row)` rows |
| `test_category_generation.ps1` | numbering runs `01..n` with no gaps or repeats, in reading order; no duplicate headings; every heading has text and bullets; no leftover placeholders |
| `test_pagination_rules.ps1` | the anchor block is contiguous and opens on page 1; overflow begins after it; no heading is separated from its opening bullets; no overflow row is split unintentionally; the profile section opens its own page |
| `test_empty_slots.ps1` | at most one empty slot, and only when the geometry requires it; it is the trailing one; no phantom rows; no stray bullets anywhere |
| `test_disclaimer.ps1` | present, not empty, placeholder replaced, on the same page as the end of the last category, before the profile section |
| `test_signature_section.ps1` | consent present with its wording; every approval row on one page; the closing block in the right order |
| `test_document_integrity.ps1` | no blank pages; brand band on page one and nothing branded in the header stories; all four profile blocks filled; plausible overall length |

Current state: **631 assertions across 16 documents, all passing.**

---

## Two things the checks deliberately do not do

**They do not hardcode the expected values.** The level→category map is read from
the same worksheet the generator reads. Writing `L13 = 7` in a test would only
prove that two copies of a number agree, and would need editing every time HR
changed a level. What is under test is that the *document matches the
configuration*, whatever the configuration currently says.

**They do not assert page counts.** A page count is an *output* of content
length. Pinning "L9 produces two pages" would fail the first time somebody added
a bullet, and would be testing the demo data rather than the engine. The only
length assertion is a sanity bound — a two-page document that came out at fifteen
means something ran away.

---

## Coverage: the levels and the stress cases

Thirteen levels, three category counts, plus three rows that exist only to push
the engine.

| Row | Level | Categories | What it exercises |
|---|---|---|---|
| L1 Operations Apprentice | L1 | 4 | shortest content; two or three bullets per category |
| L2 Customer Support Associate | L2 | 4 | short, even category count |
| L3 Logistics Coordinator | L3 | 4 | **one category far longer than the others** — uneven column heights |
| L4 Quality Analyst | L4 | 5 | **odd count** → one empty trailing slot |
| L5 Software Engineer | L5 | 5 | long bullets, odd count |
| L6 Financial Analyst | L6 | 5 | odd count, medium content |
| L7 Senior Software Engineer | L7 | 6 | first even count that overflows the anchor block |
| L8 Manufacturing Team Lead | L8 | 6 | six categories, medium bullets |
| L9 Product Manager | L9 | 6 | **very long bullets** — categories that must split |
| L10 Head of Engineering | L10 | 7 | odd count at the maximum |
| L11 Director of Operations | L11 | 7 | seven categories, long profile |
| L12 Vice President, Commercial | L12 | 7 | long everything, **long disclaimer** |
| L13 Chief Operating Officer | L13 | 7 | longest realistic content; three pages |
| Minimal Content Stress Case | L10 | 7 | **one bullet per category** — the case where everything would otherwise fit on page one, so the overflow rule has to act |
| Maximum Content Stress Case | L13 | 7 | **ten long bullets per category, long role summary** — rows taller than a page; the unsatisfiable anchor case |
| Odd Slot Stress Case | L4 | 5 | the empty-slot geometry in isolation |

Mapped against the requirements:

| Requirement | Covered by |
|---|---|
| category count per level | `test_level_counts`, all 13 levels |
| category numbering | `test_category_generation` |
| long / short responsibilities | L1, L9, L12, L13, both stress cases |
| split categories | L9, Maximum Content |
| empty category slots | L4, L5, L6, L10-L13, Odd Slot |
| long / short disclaimer | L12 (long), Minimal Content (short), the rest (generated default) |
| long profile sections | L13, Maximum Content |
| signature section | `test_signature_section`, every document |
| page boundaries | `test_pagination_rules`, every document |
| blank page prevention | `test_document_integrity`, every document |
| missing / duplicate content | `test_category_generation`, `test_document_integrity` |

---

## Why everything runs in a child process

If the VBA project does not compile, or an unhandled runtime error occurs, Office
raises a **modal dialog**. With Excel hidden, nobody can see it and nobody can
dismiss it. The macro call never returns and the automation hangs indefinitely,
reporting nothing at all.

In-process there is no way back from that. In a child process there is:
`Invoke-ScriptWithTimeout` gives up after an interval, ends the process, and
kills the Office instances *that process started* — turning an indefinite hang
into a test failure with a message.

Two related precautions, both learned the hard way:

- **The result file is deleted before the run starts.** Otherwise a killed run
  leaves the caller reading the *previous* run's output. A compile error once hid
  for a full cycle behind a stale "51 passed, 0 failed".
- **The document count on disk is checked**, not just the summary the macro
  returned. A summary claiming success while the folder is empty means the run
  died after reporting.

If a stage does time out, the fastest way to find out why is to run the macro
again and read the dialog directly — the text names the module and the error.

---

## Manual verification

Structural checks cannot see the page. Render it:

```powershell
.\tests\Export-Pdf.ps1
# -> output\pdf\*.pdf
```

Then look at each document against this list:

1. **Page 1** — brand band across the top, then title and reporting line, then
   role purpose and role summary side by side, then the responsibility grid.
2. **The grid** — two categories per row, numbered `01`, `02`, `03`… left to
   right and then down. No heading sitting alone at the foot of a page.
3. **Overflow** — for levels with more than four categories, the fifth onward
   begin on the next page, and the white space left at the foot of page one looks
   like headroom rather than an accident.
4. **The disclaimer** — directly under the last category, never alone above a
   page break.
5. **Page 2 (or 3)** — no brand band. Qualifications / Experience, then Skills /
   Key Competencies, then consent, then the signature block.
6. **The signature block** — all of it on one page, nothing split.
7. **Odd category counts** — the trailing slot is genuinely blank: no bullet, no
   indent, no phantom heading. Check L4, L5, L10-L13.
8. **No blank pages** anywhere.

The stress cases are worth a longer look than the realistic ones, since that is
where the engine is doing the most work.
