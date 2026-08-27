# Excel-Driven Job Description Generator

Type a job into a spreadsheet. Get a professionally laid-out Word document,
paginated correctly, every time — whether the role has four responsibility
categories or fourteen.

```
   Excel workbook              VBA                        Word
   ──────────────              ───                        ────
   Job Descriptions  ─────►  read + validate  ─────►  open template
   Level Config      ─────►  category engine  ─────►  fill bookmarks
   Settings          ─────►  pagination       ─────►  grow the grid
                                                      measure, correct
                                                      save
```

> **About this repository.** This is an independent portfolio implementation,
> written from scratch, inspired by a real-world document-automation problem I
> worked on. It is **not** any client's production system, and it contains no
> client code, branding, data, wording or documents. "Helvara Group", its logo,
> its colours and every job description in `data/` are invented for this
> repository.

---

## Contents

- [The problem](#the-problem)
- [What it does](#what-it-does)
- [Architecture](#architecture)
- [Technology](#technology)
- [The Excel → VBA → Word workflow](#the-excel--vba--word-workflow)
- [Pagination strategy](#pagination-strategy)
- [Performance](#performance)
- [Testing](#testing)
- [Setup](#setup)
- [Generating a job description](#generating-a-job-description)
- [Example output](#example-output)
- [Design decisions and trade-offs](#design-decisions-and-trade-offs)
- [Known limitations](#known-limitations)
- [Future improvements](#future-improvements)
- [Repository layout](#repository-layout)

---

## The problem

An HR team maintains a few hundred job descriptions. They live in a spreadsheet,
because a spreadsheet is where structured data belongs and where non-technical
people are comfortable. They have to be *published* as Word documents, because
that is what gets signed, sent to candidates and filed.

Copying between the two by hand is slow and it drifts. So automate it — and then
you meet the actual problem, which is not the copying.

**The document is not a fixed-length form.** A junior role has four
responsibility categories with two bullets each. An executive role has seven with
ten. The role summary might be one line or eight. And the layout has rules that a
naive "fill in the blanks" generator breaks immediately:

- a category heading must never sit alone at the foot of a page;
- a category may continue overleaf, but only after it has shown some content;
- the disclaimer must stay with the responsibilities it disclaims;
- a signature block must never be split across a page boundary;
- there must be no blank pages, no stray bullets, no phantom rows;
- the branding appears on page one and nowhere else.

None of that is visible until somebody prints it. All of it depends on content
nobody has written yet.

The naive fix is to special-case the levels — *if L13, force a break here* — and
that is exactly the fix that stops working the first time an author adds a
bullet. This project's answer is an engine that **measures the laid-out document
and corrects what is actually wrong**, and never asks what level it is building.

---

## What it does

- **Excel is the database.** One row per job description; column headings define
  the fields.
- **Job level drives the shape.** A `Level Config` sheet says how many
  responsibility categories each level gets. Change a number, the documents
  change. Add a level, no code changes.
- **The grid grows and shrinks itself.** Categories are laid out two-up. The
  engine clones or removes rows to fit, numbers them `01`, `02`, `03`… from their
  position, and leaves an odd count's trailing slot genuinely blank.
- **Every field is dynamic** — title, department, job family, level, reports to,
  location, role purpose, role summary, responsibilities, disclaimer,
  qualifications, experience, skills and knowledge, key competencies, consent,
  approvals.
- **Pagination is measured, not guessed.** See [below](#pagination-strategy).
- **Nothing is hardcoded.** No absolute paths, no page numbers, no category
  counts, no level-specific branches.
- **It reports what it did.** Every run writes a log, including the decisions the
  pagination engine took and why.

---

## Architecture

```
src/
  modConfig.bas            every environment-dependent value; the only module that knows a path
  modTextUtils.bas         pure string + path helpers, no Office
  modExcelReader.bas       the ONLY module that knows what a worksheet is
  modLevelConfig.bas       job level -> category count (business policy, in a sheet)
  modValidation.bas        reject bad records before Word is ever opened
  modBookmarkMapper.bas    writing data into named places in a document
  modCategoryEngine.bas    N categories -> a laid-out grid
  modPaginationEngine.bas  where the pages break
  modWordGenerator.bas     orchestration; the only owner of the Word Application
  modMain.bas              entry points: two buttons and one headless API
  modDiagnostics.bas       logging, timing, honest error text
  clsJobDescription.cls    one row of the sheet, as an object
  clsCategory.cls          a heading and its bullets; renders its own number
  clsGenerationResult.cls  success, problems, notes, per-phase timings
```

One rule shapes all of it:

> Only `modExcelReader` knows what a worksheet is. Only the Word-side modules
> know what a document is. **Nothing knows both.**

That is what lets each layer be tested on its own: validation without Word, text
handling without Office at all, pagination without thinking about spreadsheets.

Full detail, including what each decision costs: **[docs/architecture.md](docs/architecture.md)**.

---

## Technology

| | |
|---|---|
| **VBA** (Excel host) | the generator. Late-bound COM to Word, so there is no reference to add and it runs against any installed Word version. |
| **Word object model** | bookmarks, tables, styles, list templates, and `Information(wdActiveEndPageNumber)` for measuring the layout. |
| **PowerShell 7** | build and test harness. Constructs the template and the workbook from source; drives the tests. |
| **CSV** | the demo data, so it is diffable and reviewable. |
| **System.Drawing** | draws the placeholder logo, so the repository contains no third-party artwork. |

No frameworks, no package manager, no runtime to install. Windows and Office
desktop.

---

## The Excel → VBA → Word workflow

**1. Read.** `modExcelReader` locates fields by the *text in row 1*, not by column
number, and reads the whole row in **one** array access rather than one COM call
per field. Insert a column, reorder two, add `Category 9 Name` — it still works.

**2. Validate.** Everything checkable from the record alone is checked before
Word is opened, and *all* of a record's problems are reported together. Opening
Word and failing halfway leaves a half-built document and an orphan process.

**3. Open and Save As.** The template is opened **read-only** and immediately
saved under the output name. The template can never be damaged by a bug
downstream, and the document exists on disk from the first moment.

**4. Fill.** Fields are written through **bookmarks** — named ranges, so the data
can contain anything at all. Find-and-replace would corrupt a document the moment
a job title contained a word a later replacement was looking for.

**5. Build the grid.** The engine asks the *document* which table is the grid, how
many slots a row carries, and how many rows the design ships — then clones or
deletes rows to fit and writes each category as a single text assignment,
applying styles to two ranges.

**6. Paginate.** Measure, correct, re-measure. See below.

**7. Save, close, log.**

---

## Pagination strategy

The engine never predicts. Every rule is a question about the **laid-out
document** and a correction applied only when the answer is wrong.

**There is not one `If Level = "L13"` in it, and not one hardcoded page number.**

The one structural fact it uses is *how many rows the template's grid ships* —
read off the document, not written in the code. Those rows are the **anchor
block**; rows the engine added are **overflow**.

| # | Rule | How |
|---|---|---|
| 1 | Rows carrying lists are sized to content and may continue | structural |
| 2 | Anchor rows may flow at bullet level; overflow rows travel whole | structural |
| 3 | A heading is never separated from its opening bullets | **measured** |
| 4 | A row taller than a page is released to break | **measured** |
| 5 | Overflow begins after the anchor block | **measured** |
| 6 | The disclaimer is never left alone | **measured** |
| 7 | Consent and approval tables travel as units | structural |
| 8 | No trailing empty paragraphs; no blank pages | **measured** |

### The constraint that shapes everything

> Inside a table, `KeepWithNext` on **any** paragraph of a row binds the **whole
> row** to the row below it and makes it unsplittable.

So the obvious implementation of rule 3 — put `KeepWithNext` on the heading —
welds two categories together and throws both over the page. Verified
empirically. It is why keeps are *cleared* from grid rows by default and applied
only where a measurement proves a real failure.

Full detail, including the one case that is physically unsatisfiable:
**[docs/pagination.md](docs/pagination.md)**.

---

## Performance

Measured, not estimated. Numbers, method and caveats: **[docs/performance.md](docs/performance.md)**.

Optimisations applied, each for a stated reason:

- **One array read per spreadsheet row** instead of ~30 `.Cells()` round trips.
- **The level lookup is a dictionary**, built once, instead of a `Columns.Find`
  per record.
- **One Word instance per batch.** Starting Word costs far more than generating a
  document.
- **A whole category written in one text assignment**, then two style calls —
  rather than one write and one style call per bullet.
- **`Range.ParagraphFormat` written once per row** instead of looping paragraphs.
- **The blank-page audit asks per page, not per paragraph.** This was the single
  most expensive thing the engine did: `Information()` once per paragraph is
  ~120 layout queries on a three-page document, against four for the page-start
  positions.
- **One explicit repagination** before each measuring pass, instead of letting
  every measurement trigger its own.

---

## Testing

```powershell
.\tests\Run-Tests.ps1
```

| Stage | What | Where |
|---|---|---|
| 1 | 51 VBA unit assertions — text, paths, level lookup, grid arithmetic | in Excel, no Word |
| 2 | generate all 16 demo documents | Excel drives Word |
| 3 | measure every document's structure into JSON | Word |
| 4 | 631 assertions against that JSON | no Office; ~1 s |

**Current state: 51 unit assertions and 631 structural assertions, all passing
across 16 documents.**

Two things the suite deliberately does *not* do:

- **It does not hardcode expected values.** The level→category map is read from
  the same worksheet the generator reads. Writing `L13 = 7` in a test proves only
  that two copies of a number agree.
- **It does not assert page counts.** A page count is an output of content
  length; pinning it would test the demo data, not the engine.

Measurement is split from judgement so the checks can be re-run in a second
(`-SkipMeasure`) without opening Word.

Every macro call runs in a **child process with a timeout**, because a VBA
compile error raises a modal dialog behind a hidden Excel and hangs the run
forever. That is not hypothetical — it happened twice during development, and
once a *stale result file* let a compile error hide behind a previous run's
"51 passed". Both are now guarded.

Structural checks cannot see the page, so visual verification is a documented
step with a checklist: **[docs/testing.md](docs/testing.md)**.

---

## Setup

Windows, Word and Excel desktop (2016+), PowerShell 7. Nothing else.

The workbook and template are committed, so a clone is ready to run:

1. Open `data\Demo_JD_Database.xlsm` → **Enable Content**.
2. **Job Descriptions** sheet → click in the row you want → **Generate JD** (top left).
3. The document appears in `output\`.

To build from source (only needed if you change the code, data or design):

```powershell
.\build\Build-All.ps1
```

Details, configuration, and what to do when something goes wrong:
**[docs/setup.md](docs/setup.md)**.

---

## Generating a job description

**From the workbook.** The *Job Descriptions* sheet carries its own control strip
at the top left: click any cell in the row for the level you want, then press
**Generate JD**. The selection is the input — the row already names the job
level, and the level decides how many responsibility categories the document
gets. **Generate ALL JDs** sits next to it, and also on the *Start Here* sheet.

**Headless**, from PowerShell or any COM caller:

```powershell
$excel.Run("'Demo_JD_Database.xlsm'!GenerateRange", 2, 17)
```

Returns a report string. Shows nothing, prompts for nothing, leaves no Word
running. This is the entry point the test harness uses, which is what keeps it
honest.

---

## Example output

A generated L13 document, from `data/demo_jobs.csv`:

![Page 1 — masthead, reporting line, role purpose and summary, four categories](docs/images/example-page1.png)

**Page 1** — masthead; title and reporting line; role purpose and role summary
side by side; the first four responsibility categories two-up.

![Page 2 — the remaining categories and the disclaimer](docs/images/example-page2.png)

**Page 2** — categories five to seven, and the disclaimer directly under the last
of them. The overflow rule put them here; the disclaimer rule kept them together.

![Page 3 — candidate profile, consent, signatures](docs/images/example-page3.png)

**Page 3** — candidate profile, employee consent, and the approval block, whole.
No masthead: it lives in the body of page one, not in a Word header, so it
cannot repeat.

### An odd category count

![Five categories: four on page 1, the fifth overleaf beside an empty slot](docs/images/example-odd-slot.png)

Five categories in a two-up grid is three rows and six slots, so one slot is
always empty. It is **kept**, not deleted, so the column grid stays intact and
the last category does not silently widen to the full page — and it is stripped
of list formatting so it renders as genuine white space rather than as a lone
bullet. `test_empty_slots.ps1` asserts all of that.

---

## Design decisions and trade-offs

**Bookmarks, not find-and-replace.** A bookmark addresses a *location*, so the
data can say anything. Find-and-replace matches *text*, and corrupts the document
the first time a job title contains a word a later replacement wants. Cost: every
write must re-add its bookmark, because replacing a range's text deletes it.

**Styles carry all visual design; the code only assigns names.** The bullet glyph,
indent and tab stop come from a list template linked to a paragraph style, so
`modCategoryEngine` contains no font names, no sizes and no indents. A designer
can restyle a job description without a developer. Cost: the template must be
verified — `Build-Template.ps1` checks that the style really does produce a list
before it writes the file.

**Styles as structural markers.** A grid cell is a category slot if its first
paragraph uses the category heading style. A style is a deliberate mark the
author applied; a cell number or a width is a coincidence a redesign can break.

**Header-name lookup instead of column constants.** Buys immunity to the most
common change an HR administrator makes — inserting a column. Costs a dictionary
build per run.

**Text files are the source of truth; the .docx and .xlsm are build artefacts.**
A change to the generator shows up as a readable diff, never as a new binary
blob. Both binaries are committed anyway so a clone runs immediately, and
`Build-All.ps1` settles any disagreement between them.

**Measured pagination instead of computed pagination.** Costs repagination
passes, which is most of the runtime. Buys correctness on content nobody has
written yet. This is the central trade of the project and I would make it again.

**Configuration in a worksheet, not in code.** Costs a validation layer to handle
nonsense values. Buys a tool an HR administrator can adjust without a release.

**VBA, not Python + python-docx or Open XML.** VBA runs where the data already
is, needs nothing installed, and — decisively — can ask Word *where things
actually landed on the page*. An Open XML library manipulates markup; it has no
layout engine, so it cannot answer the question this project is built around.
Cost: a language with no exceptions, no package manager and no test framework,
which is why the project brings its own conventions for all three.

---

## Known limitations

- **Windows and Office desktop only.** COM automation of Word is the whole
  mechanism.
- **Three to six seconds per document**, depending on machine load. Almost all of
  it is Word laying pages out. Fine for a batch of a few hundred overnight; not
  an interactive API.
- **One Word automation at a time.** `CreateObject("Word.Application")` can
  attach to an instance somebody else is driving. The scripts detect this and
  refuse rather than risk it.
- **Building the workbook needs "Trust access to the VBA project object model."**
  Running the generator does not, so end users are not asked to change a security
  setting.
- **If the first two categories alone exceed a page, the anchor block cannot fit
  on one page.** Physically unsatisfiable rather than a defect; the engine
  degrades sensibly and the test suite states the rule in the form that stays
  true. Real data is nowhere near it.
- **The two-up grid assumes a spacer cell between slots.** A one-up or three-up
  redesign works, but a design with no spacer would need the slot-detection rule
  revisited.
- **Right-to-left scripts and complex text layout are untested.**

---

## Future improvements

- **A dry-run mode** that validates every row and reports without producing
  documents — the fastest possible feedback for an author fixing a spreadsheet.
- **Parallel generation** across several Word instances. The measured cost is
  dominated by layout, which is per-document and embarrassingly parallel; the
  obstacle is safe instance ownership, which `build/Common.ps1` already models.
- **PDF export as a first-class option**, rather than a test-harness script.
- **A visual regression check** — render each page to an image and compare
  against an approved baseline. It would catch the class of defect the structural
  checks explicitly cannot.
- **Localisation of the template's fixed wording**, so the same engine can
  produce German and English job descriptions from one workbook.
- **Version stamping**, writing the generator version and source row into the
  document's properties for traceability.

---

## Repository layout

```
build/     Build-All, Build-Template, Build-Workbook, New-DemoLogo, Common (Office session safety)
data/      demo_jobs.csv, demo_level_config.csv, demo_settings.csv, Demo_JD_Database.xlsm
docs/      architecture, pagination, word-com-primer, testing, performance, setup
output/    generated documents and logs (git-ignored)
src/       the VBA: 11 modules and 3 classes
templates/ Demo_JD_Template.docx and the generated placeholder logo
tests/     Run-Tests, Get-DocumentModel, Invoke-WorkbookMacro, Export-Pdf,
           modUnitTests.bas, checks/
```

**Start with [docs/word-com-primer.md](docs/word-com-primer.md)** if you want to
understand why any of this code looks the way it does. Everything strange in the
project is strange because of something in that document.

---

## Licence

MIT. See [LICENSE](LICENSE).
