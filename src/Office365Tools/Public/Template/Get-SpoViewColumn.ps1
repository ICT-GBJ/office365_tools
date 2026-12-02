<#
.SYNOPSIS
    Lists the columns of a list view, which a Word template can name.
.DESCRIPTION
    The columns of the view in its order, or every column that is not hidden
    when no view is named. A template names a column by its heading or its name,
    as in {{Subject}}. Reads no item and changes nothing.
.PARAMETER Library
    Title, URL name, or GUID of the list.
.PARAMETER View
    Title or GUID of a stored view.
.OUTPUTS
    One object per column: Name (internal name), Heading and RichText.
.EXAMPLE
    Get-SpoViewColumn -Library Duties -View 'Current season'
.LINK
    Get-SpoTemplateDraft
#>
function Get-SpoViewColumn {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [Alias('List', 'LibraryName')]
        [string]$Library,

        [Parameter()]
        [string]$View
    )

    $selection = Resolve-SpoListSelection -Library $Library -View $View

    foreach ($column in $selection.Column) {
        [pscustomobject]@{
            Name     = $column
            Heading  = $(if ($selection.Header[$column]) { $selection.Header[$column] } else { $column })
            RichText = $column -in $selection.RichText
        }
    }
}
