<#
.SYNOPSIS
    Downloads a Word template from SharePoint by the address of the file.
.DESCRIPTION
    Takes the address a person has: of the file itself, of the library view
    showing it, or of the browser tab it is open in. A path to a file on this
    computer is copied.

    A sharing link ('Copy link') cannot be turned into a file here and is
    refused, saying which address to copy instead.

    A template on another site than the one signed in to is fetched with a
    second sign-in for that site; the first connection stays as it is.
.PARAMETER Address
    Address of the .dotx or .docx, or a local path.
.PARAMETER Destination
    Folder to save it in. Omitted: a new folder in the temporary folder.
.OUTPUTS
    The path of the saved file.
.EXAMPLE
    $template = Save-SpoTemplate -Address 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/Letter.dotx'
.LINK
    New-SpoTemplateDocument
#>
function Save-SpoTemplate {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Address,

        [Parameter()]
        [string]$Destination
    )

    $given = $Address.Trim().Trim('"')
    if (-not $Destination) {
        $Destination = Join-Path ([System.IO.Path]::GetTempPath()) "o365tools-template-$([guid]::NewGuid().ToString('N'))"
    }
    $null = New-Item -Path $Destination -ItemType Directory -Force
    $isWord = { param([string]$Name) $Name -match '\.(dotx|docx)$' }

    if (Test-Path -LiteralPath $given -PathType Leaf) {
        if (-not (& $isWord $given)) {
            throw [System.InvalidOperationException]::new((Get-O365String 'Word.Template.NotWord' $given))
        }
        $target = Join-Path $Destination (Split-Path -Leaf $given)
        Copy-Item -LiteralPath $given -Destination $target -Force
        return $target
    }

    $uri = $null
    if (-not [uri]::TryCreate($given, [System.UriKind]::Absolute, [ref]$uri) -or $uri.Scheme -ne 'https') {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Link.Unknown' $given))
    }
    if ($uri.AbsolutePath -match '^/:[a-z]:/' -or $uri.AbsolutePath -like '*/guestaccess.aspx') {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Link.Sharing'))
    }

    $origin = $uri.GetLeftPart([System.UriPartial]::Authority)
    $query = [System.Web.HttpUtility]::ParseQueryString($uri.Query)
    $path = [uri]::UnescapeDataString($uri.AbsolutePath)

    # The browser's address of an open document names it by its id.
    $page = [regex]::Match($path, '^(?<site>.*?)/_layouts/(15/)?(Doc|WopiFrame)\.aspx$', 'IgnoreCase')
    $id = [guid]::Empty
    $byId = $page.Success -and [guid]::TryParse("$($query['sourcedoc'])".Trim('{', '}'), [ref]$id)

    $file = ''
    if (-not $byId) {
        $file = if ($query['id']) { [string]$query['id'] } else { $path }
        if (-not (& $isWord $file)) {
            throw [System.InvalidOperationException]::new((Get-O365String 'Word.Link.Unknown' $given))
        }
    }

    Assert-SpoConnection | Out-Null

    $within = if ($byId) { $page.Groups['site'].Value } else { [regex]::Match($file, '^/(sites|teams)/[^/]+', 'IgnoreCase').Value }
    $site = "$origin$within".TrimEnd('/')

    $other = Get-SpoSiteConnection -SiteUrl $site

    if ($byId) {
        $found = Invoke-PnPSPRestMethod -Url "$site/_api/web/GetFileById('$id')?`$select=ServerRelativeUrl,Name" @other
        $file = [string]$found.ServerRelativeUrl
        if (-not (& $isWord $file)) {
            throw [System.InvalidOperationException]::new((Get-O365String 'Word.Link.Unknown' $given))
        }
    }

    $name = ($file -split '/')[-1]
    Get-PnPFile -Url $file -Path $Destination -Filename $name -AsFile -Force @other
    Write-O365Log (Get-O365String 'Word.Link.Downloaded' $name) 'Info'

    return (Join-Path $Destination $name)
}
