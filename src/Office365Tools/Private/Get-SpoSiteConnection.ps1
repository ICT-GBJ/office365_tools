<#
.SYNOPSIS
    Internal: the connection to use for a site, as arguments for a PnP command.
.DESCRIPTION
    The current connection when it is to that site, or when no site is known.
    Another site gets a connection of its own, signed in to in the browser, and
    the current one stays as it is.
.PARAMETER SiteUrl
    Address of the site.
.OUTPUTS
    Hashtable to splat: empty, or Connection.
.EXAMPLE
    $on = Get-SpoSiteConnection -SiteUrl 'https://contoso.sharepoint.com/sites/team'
    Get-PnPFile -Url $file @on
#>
function Get-SpoSiteConnection {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$SiteUrl
    )

    $current = [uri]::UnescapeDataString("$($script:O365State.SiteUrl)").TrimEnd('/')
    $wanted = [uri]::UnescapeDataString($SiteUrl).TrimEnd('/')

    if (-not $current -or $current -eq $wanted) { return @{} }

    return @{ Connection = (Connect-PnPOnline -Url $SiteUrl -ClientId $script:O365State.ClientId -Interactive -ReturnConnection) }
}
