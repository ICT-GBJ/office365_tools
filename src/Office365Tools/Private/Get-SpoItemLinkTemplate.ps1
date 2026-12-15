<#
.SYNOPSIS
    Internal: the address of the page that shows one item of a list, with {ID} where
    the number of the item goes.
.DESCRIPTION
    The display form of the list, on the site's host. Where SharePoint does not
    say what it is, the route every list has, which is the fallback and not the
    default. Nothing when no site is connected.
.PARAMETER List
    The list, as Resolve-SpoList returns it.
.OUTPUTS
    The address with {ID}, or an empty string.
.EXAMPLE
    (Get-SpoItemLinkTemplate -List $list) -replace '\{ID\}', 7
#>
function Get-SpoItemLinkTemplate {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        $List
    )

    $displayForm = ''
    try {
        $displayForm = [string](Get-PnPProperty -ClientObject $List -Property DefaultDisplayFormUrl -ErrorAction Stop)
    }
    catch {
        Write-O365Log (Get-O365String 'Pdf.Export.DisplayFormFailed' $List.Title $_.Exception.Message) 'Info'
    }

    $site = [string]$script:O365State.SiteUrl
    $origin = if ($site) { ([uri]$site).GetLeftPart([System.UriPartial]::Authority) } else { '' }
    if ($displayForm -and $origin) { return "$origin$displayForm`?ID={ID}" }

    $id = $List.PSObject.Properties['Id']?.Value
    if ($site -and $id) { return "$($site.TrimEnd('/'))/_layouts/15/listform.aspx?PageType=4&ListId=$id&ID={ID}" }

    return ''
}
