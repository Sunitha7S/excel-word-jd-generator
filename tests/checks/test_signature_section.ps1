<#
    test_signature_section
    ----------------------
    The closing block - employee consent and the approval signatures - is the
    part of the document that has legal weight, and it is the part a naive
    pagination pass damages most easily.

    What must hold:

      * The consent text is present and complete. It is fixed wording that lives
        in the template, so an empty one means the template is damaged.

      * Every row of the approval table is on ONE page. A signature block split
        across a page boundary means somebody signs a sheet that does not say
        what they are agreeing to - and it is the single most likely thing to
        break when content above it grows by one line.

      * The approval block comes last, after the consent.

      * The whole closing block sits after the profile section.
#>

function Check-SignatureSection {
    param([object[]]$Models, [object]$Context)

    $results = @()

    foreach ($model in $Models) {
        # --- consent ---------------------------------------------------------
        $results += New-CheckResult -Check 'signature_section' -Case "$($model.file): consent present" `
            -Passed ([bool]$model.consent.found) -Detail 'bmEmployeeConsent resolves'

        if ($model.consent.found) {
            $results += New-CheckResult -Check 'signature_section' -Case "$($model.file): consent has wording" `
                -Passed ((([string]$model.consent.text).Trim().Length) -gt 40) `
                -Detail "$(([string]$model.consent.text).Length) characters"
        }

        # --- approval table ---------------------------------------------------
        $pages = @($model.approval.pages | Where-Object { $_ -gt 0 })
        $results += New-CheckResult -Check 'signature_section' -Case "$($model.file): approval block found" `
            -Passed ($model.approval.rowCount -ge 2) `
            -Detail "$($model.approval.rowCount) row(s) in the last table"

        if ($pages.Count -gt 0) {
            $distinct = @($pages | Select-Object -Unique)
            $results += New-CheckResult -Check 'signature_section' `
                -Case "$($model.file): approval block is not split across pages" `
                -Passed ($distinct.Count -eq 1) `
                -Detail "approval rows are on page(s) $($distinct -join ', ')"

            if ($model.consent.found -and $model.consent.page -gt 0) {
                $results += New-CheckResult -Check 'signature_section' `
                    -Case "$($model.file): approval follows the consent" `
                    -Passed ($pages[0] -ge $model.consent.page) `
                    -Detail "consent on page $($model.consent.page), approval starts on page $($pages[0])"
            }

            if ($model.profile.competencies.found -and $model.profile.competencies.page -gt 0) {
                $results += New-CheckResult -Check 'signature_section' `
                    -Case "$($model.file): closing block follows the profile" `
                    -Passed ($pages[0] -ge $model.profile.competencies.page) `
                    -Detail "competencies on page $($model.profile.competencies.page), approval on page $($pages[0])"
            }
        }
    }

    return $results
}
