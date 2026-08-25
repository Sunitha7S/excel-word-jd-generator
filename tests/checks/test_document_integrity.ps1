<#
    test_document_integrity
    -----------------------
    The defects that are not about any one section: blank pages, missing
    content, and branding appearing where it should not.

    BLANK PAGES are the headline one. A page with no body text on it prints as a
    blank sheet, and it is the classic symptom of a pagination engine that
    inserts a break without measuring first. The model records which pages carry
    text; anything missing from that list is blank. Headers and footers are
    excluded on purpose - a page carrying only "Page 3 of 4" is blank as far as
    a reader is concerned.

    BRANDING ON PAGE ONE ONLY is checked structurally rather than visually: the
    brand band is the first table in the body, so it can only be on page one, and
    the Word header stories must be empty - because anything put there would
    repeat on every page.
#>

function Check-DocumentIntegrity {
    param([object[]]$Models, [object]$Context)

    $results = @()

    foreach ($model in $Models) {
        # --- blank pages ------------------------------------------------------
        $results += New-CheckResult -Check 'document_integrity' -Case "$($model.file): no blank pages" `
            -Passed (@($model.blankPages).Count -eq 0) `
            -Detail "page count $($model.pageCount); pages with no body text: $(@($model.blankPages) -join ', ')"

        # --- branding ---------------------------------------------------------
        $results += New-CheckResult -Check 'document_integrity' -Case "$($model.file): brand band on page 1" `
            -Passed ($model.branding.firstTablePage -eq 1) `
            -Detail "the first body table is on page $($model.branding.firstTablePage)"

        $results += New-CheckResult -Check 'document_integrity' `
            -Case "$($model.file): nothing branded repeats via the page header" `
            -Passed (([string]$model.branding.headerStoryText).Trim().Length -eq 0) `
            -Detail "header stories contain: '$($model.branding.headerStoryText)'"

        # --- profile blocks present ------------------------------------------
        foreach ($key in @('qualifications', 'experience', 'skills', 'competencies')) {
            $block = $model.profile.$key
            $results += New-CheckResult -Check 'document_integrity' -Case "$($model.file): $key filled" `
                -Passed ([bool]$block.found -and [int]$block.items -gt 0) `
                -Detail "$([int]$block.items) item(s) on page $([int]$block.page)"
        }

        # --- the document is not absurdly long --------------------------------
        # Not a page-count assertion: a sanity bound. A two-page job description
        # that came out at fifteen pages means something ran away.
        $results += New-CheckResult -Check 'document_integrity' -Case "$($model.file): plausible length" `
            -Passed ($model.pageCount -ge 2 -and $model.pageCount -le 10) `
            -Detail "$($model.pageCount) pages"
    }

    return $results
}
