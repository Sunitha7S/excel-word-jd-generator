<#
    test_category_generation
    ------------------------
    What a rendered category has to look like:

      * numbered 01, 02, 03 ... in reading order, with no gaps and no repeats;
      * numbered from POSITION, so the sequence cannot depend on the data;
      * each heading carrying its own text, not a leftover placeholder;
      * no two categories the same, which is what a copy-paste error in the
        spreadsheet or a double-filled slot looks like on the page;
      * bullets present under a heading that has them in the source.

    "Reading order" means left slot then right slot, row by row - the order a
    person reads a two-up layout. A generator that filled the left column top to
    bottom and then the right column would produce a document where 01 is
    followed by 05.
#>

function Check-CategoryGeneration {
    param([object[]]$Models, [object]$Context)

    $results = @()

    foreach ($model in $Models) {
        $slots = @(Get-PopulatedSlots -Model $model)

        if ($slots.Count -eq 0) {
            $results += New-CheckResult -Check 'category_generation' -Case $model.file -Passed $false `
                -Detail 'no populated categories found'
            continue
        }

        # --- numbering ------------------------------------------------------
        $numberingOk = $true
        $numberingDetail = ''
        for ($i = 0; $i -lt $slots.Count; $i++) {
            $expectedPrefix = '{0:00}' -f ($i + 1)
            $heading = [string]$slots[$i].HeadingText
            if (-not $heading.StartsWith($expectedPrefix)) {
                $numberingOk = $false
                $numberingDetail = "position $($i + 1) should start '$expectedPrefix' but reads '$heading'"
                break
            }
        }
        $results += New-CheckResult -Check 'category_generation' -Case "$($model.file): numbering 01..n" `
            -Passed $numberingOk -Detail $numberingDetail

        # --- reading order --------------------------------------------------
        # Slots come out of the model row by row, and within a row by cell
        # index. If numbering follows that order, the layout reads correctly.
        $orderOk = $true
        $previous = [pscustomobject]@{ Row = 0; CellIndex = 0 }
        foreach ($slot in $slots) {
            if ($slot.Row -lt $previous.Row -or
                ($slot.Row -eq $previous.Row -and $slot.CellIndex -le $previous.CellIndex)) {
                $orderOk = $false
                break
            }
            $previous = $slot
        }
        $results += New-CheckResult -Check 'category_generation' -Case "$($model.file): reading order" `
            -Passed $orderOk -Detail 'categories run left to right, then down'

        # --- no duplicates --------------------------------------------------
        # Compared without the number, since the number is unique by construction.
        $titles = @($slots | ForEach-Object { ($_.HeadingText -replace '^\d\d\s+', '').Trim() })
        $unique = @($titles | Select-Object -Unique)
        $results += New-CheckResult -Check 'category_generation' -Case "$($model.file): no duplicate categories" `
            -Passed ($unique.Count -eq $titles.Count) `
            -Detail "$($titles.Count) categories, $($unique.Count) distinct"

        # --- headings carry text --------------------------------------------
        $emptyHeadings = @($titles | Where-Object { $_.Length -eq 0 })
        $results += New-CheckResult -Check 'category_generation' -Case "$($model.file): every heading has text" `
            -Passed ($emptyHeadings.Count -eq 0) `
            -Detail "$($emptyHeadings.Count) numbered heading(s) with no title"

        # --- bullets present -------------------------------------------------
        $noBullets = @($slots | Where-Object { $_.BulletCount -eq 0 })
        $results += New-CheckResult -Check 'category_generation' -Case "$($model.file): categories have bullets" `
            -Passed ($noBullets.Count -eq 0) `
            -Detail ("headings with no bullets: " + (($noBullets | ForEach-Object { $_.HeadingText }) -join '; '))

        # --- nothing left unfilled -------------------------------------------
        $results += New-CheckResult -Check 'category_generation' -Case "$($model.file): no unfilled placeholders" `
            -Passed (@($model.unresolvedPlaceholders).Count -eq 0) `
            -Detail ("left in the document: " + (@($model.unresolvedPlaceholders) -join ', '))
    }

    return $results
}
