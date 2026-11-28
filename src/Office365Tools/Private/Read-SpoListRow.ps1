<#
.SYNOPSIS
    Internal: reads the items of a list selection as rows.
.DESCRIPTION
    The second half of reading a list; Resolve-SpoListSelection is the first.

    With a view, the view's own filter and sort apply, so a document shows what
    the view shows. The row limit is left out on purpose: a view that pages on
    screen is still read whole. Without a view the list is read in pages.

    Values come structured, so a person still carries an address and a link its
    target.
.PARAMETER Selection
    What to read, as returned by Resolve-SpoListSelection.
.PARAMETER PageSize
    Items fetched per request when no view filters the list.
.PARAMETER Also
    Internal names of columns to read beside the selected ones, such as one the
    rows are sorted by and that is not shown.
.OUTPUTS
    One object per item, with ID and a property per column.
.EXAMPLE
    $rows = @(Read-SpoListRow -Selection $selection)
#>
function Read-SpoListRow {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        $Selection,

        [Parameter()]
        [ValidateRange(1, 5000)]
        [int]$PageSize = 500,

        [Parameter()]
        [string[]]$Also = @()
    )

    $fields = @(@($Selection.Column) + @($Also) | Where-Object { $_ } | Select-Object -Unique)
    $itemArguments = @{ Library = $Selection.List.Title; Field = $fields; Structured = $true }
    if ($Selection.ViewQuery) {
        $itemArguments['Query'] = "<View><Query>$($Selection.ViewQuery)</Query></View>"
    }
    else {
        $itemArguments['PageSize'] = $PageSize
    }

    Export-SpoListItem @itemArguments
}
