<#
    test_level_counts
    -----------------
    The job level decides how many responsibility categories the document gets.
    That is the one piece of business policy in the system, it lives on a
    worksheet, and this check confirms the rendered document actually obeys it.

    The expected numbers are read from the SAME sheet the generator reads. That
    is deliberate: hardcoding "L13 has 7" here would only test that two copies of
    the number agree, and would have to be edited every time HR changes a level.
    What is being tested is that the document matches the configuration -
    whatever the configuration currently says.
#>

function Check-LevelCounts {
    param([object[]]$Models, [object]$Context)

    $results = @()

    foreach ($model in $Models) {
        $level = [string]$model.jobLevel

        if (-not $Context.LevelCategories.ContainsKey($level)) {
            $results += New-CheckResult -Check 'level_counts' -Case $model.file -Passed $false `
                -Detail "The document reports job level '$level', which is not on the Level Config sheet."
            continue
        }

        $expected = [int]$Context.LevelCategories[$level]
        $populated = @(Get-PopulatedSlots -Model $model).Count

        $results += New-CheckResult -Check 'level_counts' -Case "$($model.file): category count" `
            -Passed ($populated -eq $expected) `
            -Detail "level $level expects $expected categories; the document renders $populated"

        # The count recorded on the document by the generator must agree with
        # what is actually on the page. If it does not, something removed a
        # category after it was written.
        $results += New-CheckResult -Check 'level_counts' -Case "$($model.file): recorded count agrees" `
            -Passed ($model.categoryCount -eq $populated) `
            -Detail "document variable says $($model.categoryCount), page shows $populated"

        # Grid size must be exactly ceiling(categories / slots per row): one row
        # too many is a phantom row, one too few loses a category.
        $slotsPerRow = Get-SlotsPerRow -Model $model
        if ($slotsPerRow -gt 0) {
            $expectedRows = [math]::Ceiling($expected / [double]$slotsPerRow)
            $actualRows = @($model.gridRows).Count
            $results += New-CheckResult -Check 'level_counts' -Case "$($model.file): grid row count" `
                -Passed ($actualRows -eq $expectedRows) `
                -Detail "$expected categories at $slotsPerRow per row needs $expectedRows rows; found $actualRows"
        }
    }

    return $results
}
