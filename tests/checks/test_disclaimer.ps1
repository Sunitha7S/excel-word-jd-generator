<#
    test_disclaimer
    ---------------
    The disclaimer closes the responsibilities section. Three things have to be
    true of it, and only the third is about pagination:

      1. It is there and it says something. The spreadsheet column is optional -
         the generator substitutes a standard sentence when it is blank - so an
         empty disclaimer means the fallback did not fire either.

      2. It is on the same page as the end of the last category. Because the
         profile section opens a page of its own, a disclaimer that slipped past
         the last category would sit alone above a page break: an orphan.

      3. It comes AFTER the responsibilities, not before them. Trivially true by
         construction, and worth asserting anyway - it is the cheapest possible
         guard against a future edit reordering the template.

    Both a very short and a very long disclaimer are exercised by the demo data,
    because the length is what decides whether it still fits under the last
    category.
#>

function Check-Disclaimer {
    param([object[]]$Models, [object]$Context)

    $results = @()

    foreach ($model in $Models) {
        $results += New-CheckResult -Check 'disclaimer' -Case "$($model.file): present" `
            -Passed ([bool]$model.disclaimer.found) -Detail 'bmDisclaimer resolves in the finished document'

        if (-not $model.disclaimer.found) { continue }

        # Not empty. No minimum length beyond that: one of the demo rows carries
        # a deliberately terse disclaimer, because a short one is the case where
        # the engine has the LEAST reason to move it and therefore the case a
        # length-based rule would get wrong.
        $text = [string]$model.disclaimer.text
        $results += New-CheckResult -Check 'disclaimer' -Case "$($model.file): is not empty" `
            -Passed ($text.Trim().Length -gt 0) `
            -Detail "$($text.Length) characters"

        $results += New-CheckResult -Check 'disclaimer' -Case "$($model.file): placeholder replaced" `
            -Passed (-not $text.Contains('<Disclaimer>')) -Detail $text.Substring(0, [math]::Min(60, $text.Length))

        $lastContentPage = Get-LastContentPage -Model $model
        if ($lastContentPage -gt 0) {
            # Not orphaned: the disclaimer shares the page on which the last
            # category finishes.
            $results += New-CheckResult -Check 'disclaimer' -Case "$($model.file): not orphaned" `
                -Passed ($model.disclaimer.page -eq $lastContentPage) `
                -Detail "last category ends on page $lastContentPage; disclaimer is on page $($model.disclaimer.page)"

            $results += New-CheckResult -Check 'disclaimer' -Case "$($model.file): follows the responsibilities" `
                -Passed ($model.disclaimer.page -ge $lastContentPage) `
                -Detail "disclaimer page $($model.disclaimer.page) >= last category page $lastContentPage"
        }

        # It must also come BEFORE the profile section, which starts the next
        # page. A disclaimer that ended up after it would be describing the
        # wrong section.
        if ($model.profile.qualifications.found -and $model.profile.qualifications.page -gt 0) {
            $results += New-CheckResult -Check 'disclaimer' -Case "$($model.file): precedes the profile section" `
                -Passed ($model.disclaimer.page -lt $model.profile.qualifications.page) `
                -Detail "disclaimer page $($model.disclaimer.page), profile page $($model.profile.qualifications.page)"
        }
    }

    return $results
}
