<#
    test_empty_slots
    ----------------
    An odd number of categories in a two-up grid always leaves one slot empty:
    five categories occupy three rows, which is six slots. That slot is KEPT
    rather than deleted, so the column grid stays intact and the last category
    does not silently widen to the full page.

    Keeping it is only correct if it is genuinely blank. The failure modes it
    guards against, all of which have a visible symptom on the page:

      * a STRAY BULLET - the slot's paragraph kept its list formatting, so an
        empty slot renders as a lone bullet floating in white space;
      * a PHANTOM ROW - a whole grid row with nothing in it, taking vertical
        space and able to carry a page break with it;
      * a leftover placeholder from the template.

    And the arithmetic itself: there must be at most one empty slot, it must be
    the LAST one, and it must exist exactly when the category count is odd.
#>

function Check-EmptySlots {
    param([object[]]$Models, [object]$Context)

    $results = @()

    foreach ($model in $Models) {
        if (-not $model.gridFound) { continue }

        $slotsPerRow = Get-SlotsPerRow -Model $model
        $populated = @(Get-PopulatedSlots -Model $model).Count
        $empty = @(Get-EmptySlots -Model $model)

        if ($slotsPerRow -le 0) {
            $results += New-CheckResult -Check 'empty_slots' -Case $model.file -Passed $false `
                -Detail 'no slots found in the grid'
            continue
        }

        # How many empties the geometry REQUIRES: total slots minus categories.
        $rowCount = @($model.gridRows).Count
        $expectedEmpty = ($rowCount * $slotsPerRow) - $populated

        $results += New-CheckResult -Check 'empty_slots' -Case "$($model.file): empty slot count" `
            -Passed ($empty.Count -eq $expectedEmpty) `
            -Detail "$rowCount rows x $slotsPerRow slots minus $populated categories = $expectedEmpty expected; found $($empty.Count)"

        # Never more than one: two would mean a whole row went unused.
        $results += New-CheckResult -Check 'empty_slots' -Case "$($model.file): at most one empty slot" `
            -Passed ($empty.Count -le 1) -Detail "found $($empty.Count)"

        # And it has to be the trailing one - a gap in the middle would break
        # the reading order.
        if ($empty.Count -eq 1) {
            $lastRow = ($model.gridRows | Select-Object -Last 1)
            $lastSlotCell = (@($lastRow.slots) | Select-Object -Last 1).cellIndex
            $results += New-CheckResult -Check 'empty_slots' -Case "$($model.file): the empty slot is the last one" `
                -Passed ($empty[0].Row -eq $lastRow.index -and $empty[0].CellIndex -eq $lastSlotCell) `
                -Detail "empty slot is at row $($empty[0].Row), cell $($empty[0].CellIndex); last slot is row $($lastRow.index), cell $lastSlotCell"

            # It also has to have SHED THE PANEL. A slot left on the category
            # heading style still carries the panel wash and the brand-coloured
            # bar above it, so the unused half of the last row would print as an
            # empty box with a lid on it - tidy in the object model and wrong on
            # the page.
            $blankSlot = @($lastRow.slots | Where-Object { $_.cellIndex -eq $empty[0].CellIndex })
            $blankStyle = if ($blankSlot.Count -gt 0) { [string]$blankSlot[0].styleName } else { '(not found)' }
            $results += New-CheckResult -Check 'empty_slots' -Case "$($model.file): the empty slot is undecorated" `
                -Passed ($blankStyle -eq 'JD Slot Blank') `
                -Detail "empty slot uses the '$blankStyle' style"
        }

        # --- no phantom rows --------------------------------------------------
        $phantom = @()
        foreach ($row in $model.gridRows) {
            $filled = @($row.slots | Where-Object { -not $_.isEmpty }).Count
            if ($filled -eq 0) { $phantom += "row $($row.index)" }
        }
        $results += New-CheckResult -Check 'empty_slots' -Case "$($model.file): no phantom rows" `
            -Passed ($phantom.Count -eq 0) -Detail ($phantom -join ', ')

        # --- no stray bullets anywhere in the document ------------------------
        $results += New-CheckResult -Check 'empty_slots' -Case "$($model.file): no stray bullets" `
            -Passed ($model.strayBullets -eq 0) `
            -Detail "$($model.strayBullets) bulleted paragraph(s) with no text"
    }

    return $results
}
