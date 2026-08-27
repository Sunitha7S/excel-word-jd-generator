# Setup

## What you need

| | |
|---|---|
| Windows | 10 or 11 |
| Microsoft Office | Word **and** Excel, desktop, 2016 or later (32- or 64-bit) |
| PowerShell | 7 for the build and test scripts (`pwsh`). Windows PowerShell 5.1 works too. |

Office **desktop** is not optional. The whole system is COM automation of Word;
Microsoft 365 in a browser has no object model to drive.

Nothing else. No package manager, no runtime to install, no credentials.

---

## Just run it

The workbook and the template are committed, so a fresh clone is ready to use:

1. Open `data\Demo_JD_Database.xlsm`.
2. Excel will show a yellow security bar. Click **Enable Content** — the file
   contains the generator, and without macros there is nothing to run.
3. Go to the **Job Descriptions** sheet and click anywhere in the row for the
   level you want to produce.
4. Press **Generate JD**, at the top left of that sheet. (**Generate ALL JDs**,
   beside it, does every row.)
5. The document appears in `output\`.

The **Start Here** sheet has the same instructions and a button that generates
all of them.

---

## Building from source

Only needed if you change the VBA, the demo data or the template design — but it
is worth doing once, to confirm the repository really does build from a clean
clone.

```powershell
.\build\Build-All.ps1
```

Three steps, in order:

| Step | Produces | From |
|---|---|---|
| `New-DemoLogo.ps1` | `templates\assets\demo_logo.png` | drawn in code with System.Drawing |
| `Build-Template.ps1` | `templates\Demo_JD_Template.docx` | Word automation |
| `Build-Workbook.ps1` | `data\Demo_JD_Database.xlsm` | `data\*.csv` + `src\*.bas` + `src\*.cls` |

### Close Word and Excel first

The build scripts refuse to run while either is open, and they are right to.
`New-Object -ComObject Word.Application` does not reliably start a *new* Word:
Word publishes itself in the running object table, so the call can attach to the
instance you already have open — and the script would then shut it down when it
finished, taking your unsaved documents with it.

`-Force` overrides the check. Understand what it does before using it.

### One setting you may have to change

`Build-Workbook.ps1` writes VBA into the workbook, and Excel blocks that by
default. If you see

> Excel will not expose the VBA project.

then enable it:

**File → Options → Trust Center → Trust Center Settings → Macro Settings →
Trust access to the VBA project object model**

This is only needed to *build* the workbook. Running the generator does not need
it, so nobody who merely uses the tool has to change a security setting.

---

## Configuration

Everything configurable lives on the **Settings** worksheet. Nothing is compiled
into the code.

| Key | Default | Meaning |
|---|---|---|
| `TemplatePath` | `..\templates\Demo_JD_Template.docx` | the Word template |
| `OutputFolder` | `..\output` | where documents are written; created if missing |
| `LogFolder` | `..\output\logs` | one log per run, plus `perf_log.csv` |
| `FileNameFormat` | `{level}_{title}_JD` | placeholders: `{title}` `{level}` `{department}` `{family}` |
| `MinLeadParagraphs` | `3` | how many of a category's own paragraphs must share a page with its heading |
| `OverflowStartsNewPage` | `TRUE` | do categories beyond the template's shipped grid rows begin on a new page? |
| `ShowWord` | `TRUE` | show the Word window while generating a single JD |

**Relative paths are resolved against the workbook's folder**, never against
whatever directory the process happens to be in. The workbook lives in `data\`,
so the template is `..\templates\…`. Absolute paths (`C:\JDs`, `\\server\share\JDs`)
work too.

The only absolute path in the entire system is the one Excel already knows:
`ThisWorkbook.Path`. Clone the repository anywhere and it runs.

---

## Adding a job level

No code change, no release.

1. Add a row to the **Level Config** sheet: `L14`, a description, and how many
   categories it needs.
2. If it needs more categories than the sheet has columns for, add the next pair
   of columns to **Job Descriptions**: `Category 9 Name` and
   `Category 9 Responsibilities`. The reader finds columns by their heading text,
   so their position does not matter.
3. Fill in a row and generate.

The Word template does not change either. The grid grows and shrinks to fit,
cloning its own rows.

---

## Using your own branding

1. Replace `templates\assets\demo_logo.png`. It sits on a dark band, so a
   light-on-transparent PNG works best.
2. Edit the palette at the top of `build\Build-Template.ps1` (`$colInk`,
   `$colAccent`, `$colMuted`) and the consent wording and signatory titles
   further down.
3. Re-run `.\build\Build-Template.ps1`.

Or open the `.docx` in Word and edit it directly — the generator only needs the
bookmarks and the style names to survive. `Build-Template.ps1` verifies both
before writing, and `modValidation.ValidateTemplate` checks them again at run
time, so a template that has lost a bookmark says so instead of quietly
producing a document with a field missing.

---

## Running the tests

```powershell
.\tests\Run-Tests.ps1            # unit tests, generate all, measure, check
.\tests\Run-Tests.ps1 -Build     # rebuild the template and workbook first
.\tests\Run-Tests.ps1 -SkipMeasure   # re-run only the checks (about a second)
```

A report is written to `tests\results\test-report.md`. See
[testing.md](testing.md).

---

## When something goes wrong

**"The macro may not be available in this workbook."** The VBA project does not
compile. Run the macro again and read the dialog: it names the module and the
error.

**A run hangs.** Office is showing a modal dialog behind a hidden window. The
test harness handles this with a watchdog; if you hit it interactively, check
`Get-Process winword,excel` for instances with no window.

**"Permission denied" writing a document.** An earlier automation run left an
invisible Word or Excel holding the file. Same check.

**Never force-kill Word while a document is open** — Word remembers the file as
having caused a serious error, and the next open blocks on a recovery dialog.
Close documents first.

Every run writes a log to `output\logs\`, including what the pagination engine
decided and why.
