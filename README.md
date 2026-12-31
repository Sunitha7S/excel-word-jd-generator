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

The company, logo, colours and every job description in `data/` are invented
demo material.

## The problem

Job descriptions live in a spreadsheet, because that is where structured data
belongs and where non-technical people are comfortable. They get published as
Word documents, because that is what gets signed and filed. Copying between
the two by hand is slow and it drifts.

The hard part is not the copying. A junior role has four responsibility
categories with two bullets each; an executive role has seven with ten. And
the layout has rules a naive generator breaks immediately:

- a category heading must never sit alone at the foot of a page;
- the disclaimer must stay with the responsibilities it disclaims;
- a signature block must never split across a page boundary;
- no blank pages, no stray bullets, no phantom rows;
- the branding appears on page one and nowhere else.

Special-casing levels — *if L13, force a break here* — stops working the
first time an author adds a bullet. This generator instead **measures the
laid-out document and corrects what is actually wrong**, and never asks what
level it is building.

## What it does

- **Excel is the database.** One row per job; column headings define fields.
- **Level drives the shape.** A `Level Config` sheet sets how many categories
  each level gets. Change a number, the documents change.
- **The grid grows and shrinks itself**, numbers categories from position,
  and leaves an odd count's trailing slot genuinely blank.
- **Pagination is measured, not guessed** — see [docs/pagination.md](docs/pagination.md).
- **Nothing is hardcoded.** No absolute paths, page numbers or level branches.
- **Every run writes a log**, including the pagination decisions and why.

## Quick start

Windows, Word and Excel desktop (2016+), PowerShell 7. Nothing else.

1. Open `data\Demo_JD_Database.xlsm` → **Enable Content**.
2. On **Job Descriptions**, click in the row you want → **Generate JD**.
3. The document appears in `output\`.

To rebuild the workbook and template from source:

```powershell
.\build\Build-All.ps1
```

Before loading new data, check the CSV first:

```powershell
python tools\validate_jobs_csv.py data\demo_jobs.csv data\demo_level_config.csv
```

Setup details and troubleshooting: [docs/setup.md](docs/setup.md).

## How it works

1. **Read** — fields are found by the text in row 1, not column numbers, and
   each row is read in one array access.
2. **Validate** — every problem in a record is reported together, before Word
   is opened.
3. **Open and Save As** — the template opens read-only, so a bug downstream
   cannot damage it.
4. **Fill** — through bookmarks, so the data can contain anything.
5. **Build the grid** — rows are cloned or removed to fit the categories.
6. **Paginate** — measure, correct, re-measure.
7. **Save, close, log.**

One rule shapes the code: only `modExcelReader` knows what a worksheet is,
only the Word-side modules know what a document is, and nothing knows both.
That is what lets each layer be tested on its own. Detail:
[docs/architecture.md](docs/architecture.md), and
[docs/word-com-primer.md](docs/word-com-primer.md) explains why the code
looks the way it does.

## Example output

![Page 1](docs/images/example-page1.png)

Page 1 — masthead, reporting line, role purpose and summary, first four
categories two-up.

![Page 2](docs/images/example-page2.png)

Page 2 — remaining categories with the disclaimer kept under them.

![Page 3](docs/images/example-page3.png)

Page 3 — candidate profile, consent and the approval block, whole.

## Testing

```powershell
.\tests\Run-Tests.ps1
```

51 VBA unit assertions, then all 16 demo documents are generated and checked
with 631 structural assertions. The suite does not hardcode expected values
or assert page counts — a page count tests the demo data, not the engine.
Detail: [docs/testing.md](docs/testing.md). Performance notes:
[docs/performance.md](docs/performance.md).

## Known limitations

- Windows and Office desktop only; COM automation of Word is the mechanism.
- Three to six seconds per document, mostly Word laying pages out.
- One Word automation at a time; the scripts refuse to attach to a Word
  instance somebody else is driving.
- Right-to-left scripts and complex text layout are untested.

## Repository layout

```
build/      build scripts for template and workbook
data/       demo CSVs and the ready-to-run workbook
docs/       architecture, pagination, testing, performance, setup
src/        the VBA modules and classes
templates/  the Word template and placeholder logo
tests/      PowerShell test harness and structural checks
tools/      small helpers, including the CSV validator
```

## Licence

MIT. See [LICENSE](LICENSE).
