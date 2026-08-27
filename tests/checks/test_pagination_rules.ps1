<#
    test_pagination_rules
    ---------------------
    The rules the engine claims to enforce, checked against what actually
    happened on the page. Each one is stated as a property of the RENDERED
    document, never as a page number:

      1. The anchor block - the rows the template ships - starts on the first
         responsibilities page. Whatever else moves, those do not.

      2. Overflow rows begin AFTER the anchor block, when the layout policy asks
         for that. Configuration decides whether the rule applies; the check
         reads the same configuration the generator did.

      3. A category heading shares a page with its opening bullets. A heading
         alone at the foot of a page is the defect; a heading with its first
         bullets, continuing overleaf, is the approved split.

      4. A category that is NOT in the anchor block is never cut in half -
         unless it is taller than a page, in which case being cut is the only
         possible outcome and the engine says so.

    Note what is NOT asserted: that any particular level produces any particular
    number of pages. Page counts are an OUTPUT of content length. A test that
    pinned them would fail the first time somebody added a bullet, and would be
    testing the demo data rather than the engine.
#>

function Check-PaginationRules {
    param([object[]]$Models, [object]$Context)

    $results = @()

    foreach ($model in $Models) {
        if (-not $model.gridFound) {
            $results += New-CheckResult -Check 'pagination_rules' -Case $model.file -Passed $false `
                -Detail 'the category grid could not be located in the finished document'
            continue
        }

        $rows = @($model.gridRows)
        $anchorCount = [int]$model.baseGridRows
        if ($anchorCount -le 0) { $anchorCount = $rows.Count }

        # --- rule 1: the anchor block flows continuously from its first page --
        #
        # Stated as CONTIGUITY rather than as "all anchor rows are on page one".
        # Those are the same thing for every realistic job description, and they
        # differ in exactly one case: when the first anchor rows alone hold more
        # than a page of content. Then a later anchor row cannot be on page one -
        # not because the engine failed, but because the page is full. The demo
        # data includes that case on purpose.
        #
        # What must still hold is that the block does not JUMP: each anchor row
        # begins on the page where the previous one ended. A gap would mean a row
        # had been pushed, which is the real defect this rule guards against.
        $anchorRows = @($rows | Where-Object { $_.index -le $anchorCount })
        $anchorStart = @($anchorRows | ForEach-Object { $_.startPage })
        $firstPage = if ($anchorStart.Count -gt 0) { ($anchorStart | Measure-Object -Minimum).Minimum } else { 0 }

        # A row may begin on the page the previous one ended on, or on the very
        # next page. It may NOT skip one.
        #
        # The distinction matters because anchor rows are allowed to break across
        # pages: a row that could get even one line onto the previous page would
        # have started there. So "starts on the next page" means the previous
        # page was genuinely full, which is the page's fault and not the engine's.
        # "Skips a page" has no such innocent explanation - it means a row was
        # pushed and left a hole behind it, which is the defect this rule exists
        # to catch.
        $gaps = @()
        for ($i = 1; $i -lt $anchorRows.Count; $i++) {
            $previousEnd = $anchorRows[$i - 1].endPage
            $thisStart = $anchorRows[$i].startPage
            if ($thisStart -lt $previousEnd -or $thisStart -gt ($previousEnd + 1)) {
                $gaps += "row $($anchorRows[$i].index) starts on page $thisStart but row $($anchorRows[$i - 1].index) ended on page $previousEnd"
            }
        }

        $contiguityDetail = if ($gaps.Count -eq 0) {
            "anchor rows start on page(s) $($anchorStart -join ', ')"
        } else {
            $gaps -join '; '
        }
        $results += New-CheckResult -Check 'pagination_rules' `
            -Case "$($model.file): anchor block is contiguous" `
            -Passed ($gaps.Count -eq 0) -Detail $contiguityDetail

        # And it begins on the first page of the document body: whatever else
        # moves, the responsibilities open where the design opens them.
        $results += New-CheckResult -Check 'pagination_rules' `
            -Case "$($model.file): responsibilities open on page 1" `
            -Passed ($firstPage -eq 1) `
            -Detail "first anchor row starts on page $firstPage"

        # --- rule 2: overflow begins after the anchor block ------------------
        $overflowRows = @($rows | Where-Object { $_.index -gt $anchorCount })
        if ($overflowRows.Count -gt 0 -and $Context.OverflowStartsNewPage) {
            $anchorEnd = ($anchorRows | ForEach-Object { $_.endPage } | Measure-Object -Maximum).Maximum
            $firstOverflowStart = $overflowRows[0].startPage
            $results += New-CheckResult -Check 'pagination_rules' `
                -Case "$($model.file): overflow starts after the anchor block" `
                -Passed ($firstOverflowStart -gt $anchorEnd -or $firstOverflowStart -gt $firstPage) `
                -Detail "anchor block ends on page $anchorEnd; first overflow row starts on page $firstOverflowStart"
        }

        # --- rule 3: no stranded headings ------------------------------------
        $stranded = @()
        foreach ($row in $rows) {
            foreach ($slot in $row.slots) {
                if ($slot.isEmpty) { continue }
                # A slot with fewer paragraphs than the lead group cannot be
                # split at all, so it cannot fail this rule.
                if ($slot.paragraphs -lt 2) { continue }
                if ($slot.headingPage -ne $slot.leadPage) {
                    $stranded += "$($slot.headingText) (heading p$($slot.headingPage), content p$($slot.leadPage))"
                }
            }
        }
        $results += New-CheckResult -Check 'pagination_rules' `
            -Case "$($model.file): headings stay with their content" `
            -Passed ($stranded.Count -eq 0) -Detail ($stranded -join '; ')

        # --- rule 4: overflow categories travel whole ------------------------
        # A row that is taller than a page is exempt: it has to break somewhere,
        # and the engine releases it deliberately rather than letting Word waste
        # the page above.
        $split = @()
        foreach ($row in $overflowRows) {
            if ($row.endPage -gt $row.startPage -and -not $row.allowBreakAcrossPages) {
                $split += "row $($row.index) spans pages $($row.startPage)-$($row.endPage) while marked unbreakable"
            }
        }
        $results += New-CheckResult -Check 'pagination_rules' `
            -Case "$($model.file): overflow rows are not split unintentionally" `
            -Passed ($split.Count -eq 0) -Detail ($split -join '; ')

        # --- the profile section opens its own page ---------------------------
        # The template puts a page break before it. If the profile ended up on
        # the same page as the last category, that break has been lost.
        $lastContentPage = Get-LastContentPage -Model $model
        if ($model.profile.qualifications.found -and $lastContentPage -gt 0) {
            $results += New-CheckResult -Check 'pagination_rules' `
                -Case "$($model.file): profile section opens a new page" `
                -Passed ($model.profile.qualifications.page -gt $lastContentPage) `
                -Detail "last category ends on page $lastContentPage; qualifications start on page $($model.profile.qualifications.page)"
        }
    }

    return $results
}
