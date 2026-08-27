# Architecture

## The shape of the thing

```
  Excel workbook                     VBA                        Word
  ──────────────                     ───                        ────
  Job Descriptions ─┐
  Level Config     ─┼──► modExcelReader ──► clsJobDescription
  Settings         ─┘         │                    │
                              │                    ▼
                        modLevelConfig       modValidation ──► refuse, with reasons
                              │                    │
                              │                    ▼
                        modConfig ──────────► modWordGenerator ──► open template
                                                   │                     │
                                        ┌──────────┼──────────┐          ▼
                                        ▼          ▼          ▼      Save As output
                             modBookmarkMapper  modCategoryEngine     │
                                        │          │                  │
                                        └────┬─────┘                  │
                                             ▼                        │
                                    modPaginationEngine ──────────────┘
                                             │
                                             ▼
                                     clsGenerationResult ──► log / message box / test harness
```

One direction of travel, and one rule that shapes everything else:

> **Only `modExcelReader` knows what a worksheet is. Only `modWordGenerator`,
> `modBookmarkMapper`, `modCategoryEngine` and `modPaginationEngine` know what a
> document is. Nothing knows both.**

That is what makes the system testable one layer at a time. `modValidation` can
reject a record with no Word running. `modTextUtils` can be exercised in
milliseconds. The pagination engine can be reasoned about without thinking about
spreadsheets at all.

---

## The modules

### `modConfig` — every environment-dependent value

Nothing else is allowed to know a file path, a folder name or a policy switch.
They ask `modConfig`, which reads the **Settings** worksheet once per run and
falls back to defaults when a key is missing.

The only absolute path in the system is the one Excel already knows —
`ThisWorkbook.Path`. Every relative setting is resolved against it, and `..` is
collapsed so that log lines carry a path a person can read. Clone the repository
anywhere, on any machine, and it runs.

`modConfig` also owns the bookmark names, the style names and the document
variable names, so a typo shows up in one place rather than thirteen.

### `modTextUtils` — pure string and path helpers

Same input, same output, no side effects, no Office. It is the one module the
unit tests can exercise without opening an application, and it keeps the
Office-aware modules free of fiddly string code.

It also owns one decision with real consequences: multi-line values are joined
with a bare `vbCr`, because that is what Word turns into separate paragraphs. A
`vbCrLf` produces one paragraph containing line breaks — and a bulleted list
built that way shows a single bullet.

### `modExcelReader` — the only module that knows about worksheets

**Header-driven, not position-driven.** Fields are located by the text in row 1.
Insert a column, reorder two of them, add `Category 8 Name` and
`Category 8 Responsibilities` for a new job level — this module finds them
without an edit. The earlier version of this idea that hardcoded `COL_TITLE = 2`
broke the first time somebody inserted a column in front of it, which is exactly
the kind of change an HR administrator makes without telling anyone.

**One array read per row.** Every `.Cells(r, c).Value` is a COM round trip out of
the VBA host and into Excel. A job description has around thirty fields; reading
them one at a time costs thirty round trips per record, and reading the whole row
into a `Variant` array costs one.

### `modLevelConfig` — the one piece of business policy

"How many responsibility categories does this job level get?" lives in a
worksheet, not in code. An HR administrator can add a level, or change L7 from
six categories to seven, without a developer and without a release.

Loaded once per run into a dictionary. The obvious alternative — `Columns.Find`
per record — is a worksheet search per job, performing thirteen of them to answer
thirteen questions about the same small table.

### `clsJobDescription`, `clsCategory`, `clsGenerationResult`

The first version of a tool like this passes parallel arrays around —
`catNames()`, `catBullets()`, plus eight loose strings — and every function grows
a longer signature than the one before it. One object per concept instead:

- **`clsCategory`** — a heading and its bullets. It renders its own numbered
  block, and the `01` comes from the category's **position**, never from the
  data. Categories therefore cannot be numbered wrongly, duplicated or skipped by
  a data-entry mistake, and a re-ordered spreadsheet renumbers itself.
- **`clsJobDescription`** — one row of the sheet, with the splitting and cleaning
  done in the property setters so no caller can forget it.
- **`clsGenerationResult`** — what came back from one attempt: success, output
  path, problems, notes, per-phase timings. The generator returns this **instead
  of showing a message box**. Whether the outcome is shown to a person, appended
  to a log or asserted on by the test harness is then the caller's decision, and
  the same code path serves all three. It is the reason the batch runner can be
  headless.

### `modValidation` — fail before Word is opened

Opening Word, saving a copy of the template and discovering halfway through that
category 5 is blank leaves a half-built document on disk and a Word instance to
clean up. Everything checkable from the record alone is checked first, and **all**
of a record's problems are reported together — an author with three empty cells
should not have to run the tool three times.

Two severities, deliberately distinguished:

- **Problem** — the document would be wrong; do not generate.
- **Note** — the document is fine, but the author should know. An empty
  Qualifications block is a note; silence about it is how an empty section
  reaches a candidate.

`ValidateTemplate` additionally checks the opened document for the bookmarks and
styles the generator writes into, so a template that has been edited and had a
bookmark deleted reports *that*, instead of producing a document with a field
mysteriously missing.

### `modBookmarkMapper` — putting data into named places

Bookmark writes, style application, the cell-content-range primitive, and the
page-number measurement. Its header comment is the short version of
[word-com-primer.md](word-com-primer.md); the long version explains why every
write re-adds its bookmark.

### `modCategoryEngine` — N categories into a laid-out grid

The template arranges categories two-up: one table whose every row is
`[ slot | spacer | slot ]`. One row therefore carries two categories, and the
number of rows is `ceiling(categories / slots-per-row)`.

**Nothing about the geometry is written in the module.** It asks the document:

| Question | Answer comes from |
|---|---|
| Which table is the grid? | the one containing `bmCategoryGrid` |
| How many slots does a row carry? | count the cells whose first paragraph uses the category heading style |
| How many rows does the design ship? | `Rows.Count`, read **before** the first clone |

A designer can re-issue the template three-up, or with three shipped rows instead
of two, and this code does not change. That is the difference between a generator
and a script that happens to work on one file.

The count of shipped rows is written onto the finished document as a **document
variable**, which is how the pagination engine — and the test harness, reading
the file long afterwards — learns it without a global and without depending on
call order.

### `modPaginationEngine` — where the pages break

Its own document: [pagination.md](pagination.md).

### `modWordGenerator` — orchestration, and the only owner of Word

```
open template (read-only)
  └─► Save As the output file          (breaks the link to the template)
        └─► write the bookmarked fields
              └─► build the responsibility grid
                    └─► apply pagination
                          └─► save and close
```

Save-As happens **before any edit**, so the template file can never be damaged by
a bug downstream, and the document is on disk from the first moment — a crash
halfway through leaves a diagnosable artefact rather than nothing.

It also owns the Word session, because `GetObject(, "Word.Application")` attaches
to an *already running* Word and quitting that instance closes the user's own
documents. The module records whether it *created* Word and only ever quits an
instance it owns.

### `modMain` — the entry points

Exactly two ways in, sharing one implementation:

| | |
|---|---|
| `GenerateSelectedJD`, `GenerateAllJDs` | the worksheet buttons. They talk to a person: message boxes, Word left visible. |
| `GenerateRange(first, last)` | the headless API. Returns a string, shows nothing. This is what the PowerShell harness calls. |

The rule that keeps them honest: **nothing below `RunBatch` may display
anything.** Every message travels back on the `clsGenerationResult`. A `MsgBox`
buried in a helper is what turns an automated suite into a hung process.

**The selection is the input.** `GenerateSelectedJD` reads `ActiveCell.Row`, so
the operator's workflow is *click the row you want, press Generate JD* — no
dropdown to keep in step with the data, and no second place for the job level to
be chosen wrongly. The row already names the level, and the level decides the
shape of the document. The buttons live in a control strip at the top left of
the **Job Descriptions** sheet, where the rows being chosen between are. Row 1
is tall enough to hold them above the column headings, which stay in row 1 —
`modExcelReader` locates every field by the text there, so moving the headings
would be a code change rather than a cosmetic one.

### `modDiagnostics` — logging, timing, and honest error text

VBA has no exceptions and no stack trace, so the project uses a convention:

- a routine that can fail takes a `clsGenerationResult` and records the problem
  on it, rather than raising;
- `On Error GoTo` appears only at the boundaries, and the handler always restores
  the application state it changed before it reports;
- `On Error Resume Next` wraps a single statement whose failure is expected and
  harmless, and is always closed with `On Error GoTo 0`.

Anything that swallows an error silently is a bug, not a style choice.

Log lines are buffered and written once at the end of a run: appending to a file
per line would add a file-system round trip to every step being measured, which
would corrupt the measurement.

---

## What is source and what is built

```
  data/demo_jobs.csv          ─┐
  data/demo_level_config.csv  ─┼──► build/Build-Workbook.ps1 ──► data/Demo_JD_Database.xlsm
  data/demo_settings.csv      ─┤
  src/*.bas, src/*.cls        ─┘

  build/New-DemoLogo.ps1      ────► templates/assets/demo_logo.png ─┐
                                                                    ├─► templates/Demo_JD_Template.docx
  build/Build-Template.ps1    ───────────────────────────────────────┘
```

**The text files are the source of truth.** The workbook and the template are
build artefacts. They are committed as well — so a clone can be opened and run
without a build step — but a change to the generator shows up as a readable diff,
never as a new binary blob, and `build/Build-All.ps1` settles any argument
between a binary and its sources.

This is also what makes the project reviewable. A reviewer can read every line
that matters in a text editor.

---

## Design decisions, and what they cost

**Header-name lookup instead of column constants.** Costs one dictionary build
per run. Buys immunity to the most common change an HR administrator makes.

**A single grid table instead of the grid spread across several tables.** The
layout convention this template follows often puts the first row and the rest in
separate tables. Keeping them in one means "the slot rows" is exactly "the rows
of this table", and the engine never walks a table boundary to decide what is a
category. Cost: the template builder has to keep consecutive tables apart with a
spacer paragraph, since Word welds adjacent tables together.

**Styles as structural markers.** A cell is a slot if its first paragraph uses
the category heading style. A style is a deliberate mark the template author
applied; a cell number or a width is a coincidence a design tweak can break.
Cost: a hand edit that clears formatting on a slot cell makes it invisible to the
engine — which is why `Build-Template.ps1` verifies the marker before writing.

**Write the whole category as one string, then style two ranges.** A seven-
category document with eight bullets each is 7 text writes and 14 style calls,
against 56 writes and 56 style calls done one bullet at a time — and one reflow
per insertion instead of one per category.

**Measured pagination instead of computed pagination.** Costs repagination
passes, which is most of the runtime. Buys correctness on content the author has
not written yet. See [pagination.md](pagination.md) and
[performance.md](performance.md).

**Configuration in a worksheet rather than in code.** Costs a validation layer to
handle nonsense values. Buys a tool an HR administrator can adjust.
