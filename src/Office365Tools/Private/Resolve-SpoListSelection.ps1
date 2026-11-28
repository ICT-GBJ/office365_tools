<#
.SYNOPSIS
    Internal: works out what of a list is read -- its columns, their headings,
    and the view whose filter and sort apply.
.DESCRIPTION
    The first half of reading a list, shared by everything that turns a list
    into a document, so that no output format has to know how a list is read.

    No item is fetched here. A caller can therefore still refuse a column
    before the items are read; Read-SpoListRow then reads them.

    The columns are -Field when given, else the view's, else the list's visible
    ones. A view's clickable title column is replaced by 'Title', which is
    where the value is.
.PARAMETER Library
    Title, URL name, or GUID of the list.
.PARAMETER View
    Title or GUID of a stored view. Omitted: no view, the whole list.
.PARAMETER Field
    Internal names of the columns to read, in order. Overrides the view's.
.OUTPUTS
    PSCustomObject with PSTypeName 'Office365Tools.ListSelection': List,
    ViewTitle, ViewQuery, Column, Header (internal name to heading) and
    RichText (the columns that hold HTML).
.EXAMPLE
    $selection = Resolve-SpoListSelection -Library Duties -View 'Open tasks'
#>
function Resolve-SpoListSelection {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Library,

        [Parameter()]
        [string]$View,

        [Parameter()]
        [string[]]$Field
    )

    Assert-SpoConnection | Out-Null
    $list = Resolve-SpoList -Identity $Library

    $viewFields = @()
    $viewQuery = $null
    $viewTitle = ''
    if ($View) {
        # The name someone typed, mapped to the view it belongs to.
        $listView = Resolve-SpoView -List $list -Identity $View
        Write-O365Log (Get-O365String 'Pdf.Export.ViewResolved' $listView.Title $listView.Id) 'Info'

        $viewFields = @($listView.ViewFields)
        $viewQuery = $listView.ViewQuery
        $viewTitle = $listView.Title
    }

    # Display names, so a document reads the way the list does. Internal names
    # are what everything else here works in, because that is what a value can
    # be looked up by.
    $header = @{}
    $listFields = @(Get-PnPField -List $list)
    foreach ($listField in $listFields) {
        $header[$listField.InternalName] = $listField.Title
    }

    # Enhanced rich text columns hold HTML. Knowing which they are is what lets
    # them be shown as text with their links instead of tags.
    $richColumns = @($listFields |
            Where-Object {
                $_.PSObject.Properties['TypeAsString'] -and $_.TypeAsString -eq 'Note' -and
                $_.PSObject.Properties['SchemaXml'] -and "$($_.SchemaXml)" -match 'RichText="TRUE"'
            } |
            ForEach-Object { $_.InternalName })

    $columns = if ($Field) {
        $Field
    }
    elseif ($viewFields.Count -gt 0) {
        @($viewFields | Where-Object { $_ -notin 'LinkTitleNoMenu', 'LinkTitle2', 'Edit', 'DocIcon', 'LinkFilename' })
    }
    else {
        @($listFields |
                Where-Object { -not $_.Hidden -and $_.InternalName -notin 'ContentType', 'Attachments', '_UIVersionString' } |
                ForEach-Object { $_.InternalName })
    }

    # LinkTitle is the view's clickable title column; the value lives in Title,
    # and asking for LinkTitle gets an empty cell.
    $columns = @($columns | ForEach-Object { if ($_ -eq 'LinkTitle') { 'Title' } else { $_ } } | Select-Object -Unique)

    [pscustomobject]@{
        PSTypeName = 'Office365Tools.ListSelection'
        List       = $list
        ViewTitle  = $viewTitle
        ViewQuery  = $viewQuery
        Column     = $columns
        Header     = $header
        RichText   = $richColumns
    }
}
