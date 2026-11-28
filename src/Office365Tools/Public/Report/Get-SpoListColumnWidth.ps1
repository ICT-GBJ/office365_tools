<#
.SYNOPSIS
    Says how wide each column of a list would be printed.
.DESCRIPTION
    Reads the list as Export-SpoListPdf does and works out the widths the
    export would give the columns, so they can be looked at -- and changed with
    -ColumnWidth -- before printing. Nothing is written.

    The widths are what the columns are given, not a limit: a column still grows
    rather than clipping its text. A list or view with no rows has no widths.
.PARAMETER Library
    Title, URL name, or GUID of the list.
.PARAMETER View
    Title or GUID of a stored view whose columns and filter apply.
.PARAMETER Orientation
    Landscape (the default) or Portrait.
.PARAMETER PaperSize
    A4 (the default), A3, A5, Letter or Legal.
.PARAMETER PageSize
    Items fetched per request when no view filters the list.
.OUTPUTS
    One object per printed column, in order: Column (internal name), Heading and
    Width, such as '24.5mm'.
.EXAMPLE
    Get-SpoListColumnWidth -Library Duties -View 'Current season'
.LINK
    Export-SpoListPdf
#>
function Get-SpoListColumnWidth {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [Alias('List', 'LibraryName')]
        [string]$Library,

        [Parameter()]
        [string]$View,

        [Parameter()]
        [ValidateSet('Portrait', 'Landscape')]
        [string]$Orientation = 'Landscape',

        [Parameter()]
        [ValidateSet('A3', 'A4', 'A5', 'Letter', 'Legal')]
        [string]$PaperSize = 'A4',

        [Parameter()]
        [ValidateRange(1, 5000)]
        [int]$PageSize = 500
    )

    $selection = Resolve-SpoListSelection -Library $Library -View $View
    $rows = @(Read-SpoListRow -Selection $selection -PageSize $PageSize)
    if ($rows.Count -eq 0) { return }

    $render = ConvertTo-SpoPrintHtml -Row $rows -Column $selection.Column -Header $selection.Header `
        -RichText $selection.RichText -Orientation $Orientation -PaperSize $PaperSize

    foreach ($column in $selection.Column) {
        [pscustomobject]@{
            Column  = $column
            Heading = $(if ($selection.Header[$column]) { $selection.Header[$column] } else { $column })
            Width   = $render.Width[$column]
        }
    }
}
