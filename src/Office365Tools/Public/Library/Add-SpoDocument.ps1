<#
.SYNOPSIS
    Uploads a file into the folder of a document library, by the folder's
    address.
.DESCRIPTION
    Takes the address a person has of the folder, from the browser's address bar.
    A file already there is not replaced: the new one gets the time added to its
    name. After the upload the size in SharePoint is compared with the size of
    the file, so 'uploaded' means it arrived whole.

    A folder on another site than the one signed in to is signed in to
    separately; the first connection stays as it is.
.PARAMETER Path
    The file to upload.
.PARAMETER FolderUrl
    Address of a folder in a document library. A folder that is not there yet is
    created.
.OUTPUTS
    PSCustomObject with Url, FolderUrl, Name and Length.
.EXAMPLE
    Add-SpoDocument -Path ./minutes.pdf -FolderUrl 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/Minutes'
.LINK
    ConvertFrom-SpoAddress
#>
function Add-SpoDocument {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [Parameter(Mandatory, Position = 1)]
        [ValidateNotNullOrEmpty()]
        [string]$FolderUrl
    )

    $file = Get-Item -LiteralPath $Path
    $address = ConvertFrom-SpoAddress -Address $FolderUrl
    if (-not $address.Library -or $address.Library -in 'Lists', 'SitePages') {
        throw [System.InvalidOperationException]::new((Get-O365String 'Library.Upload.NotLibrary' $FolderUrl))
    }
    $folder = (@($address.Library, $address.RemoteFolder) | Where-Object { $_ }) -join '/'

    Assert-SpoConnection | Out-Null
    $on = Get-SpoSiteConnection -SiteUrl $address.SiteUrl

    $name = $file.Name
    if (Get-PnPFolderItem -FolderSiteRelativeUrl $folder -ItemName $name -ItemType File @on -ErrorAction SilentlyContinue) {
        $name = '{0}-{1}{2}' -f $file.BaseName, (Get-Date -Format 'yyyyMMdd_HHmmss'), $file.Extension
    }

    if (-not $PSCmdlet.ShouldProcess("$($address.SiteUrl)/$folder/$name", (Get-O365String 'Library.Upload.Action'))) { return }

    $null = Add-PnPFile -Path $file.FullName -Folder $folder -NewFileName $name @on -ErrorAction Stop

    $there = Get-PnPFolderItem -FolderSiteRelativeUrl $folder -ItemName $name -ItemType File @on
    if (-not $there -or [long]$there.Length -ne $file.Length) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Library.Upload.Mismatch' $name))
    }

    $escape = { param([string]$Value) (($Value -split '/') | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/' }
    $folderAddress = "$($address.SiteUrl.TrimEnd('/'))/$(& $escape $folder)"
    Write-O365Log (Get-O365String 'Library.Upload.Done' $name $folderAddress) 'Success'

    [pscustomobject]@{
        Url       = "$folderAddress/$([uri]::EscapeDataString($name))"
        FolderUrl = $folderAddress
        Name      = $name
        Length    = $file.Length
    }
}
