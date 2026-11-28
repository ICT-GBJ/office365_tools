<#
.SYNOPSIS
    Connects to a SharePoint Online site.
.DESCRIPTION
    The single entry point for authentication. Every other command in this
    module expects a connection made here (or at least a live PnP connection).

    Two ways to call it:

      By profile  - reads site URL and client ID from config/profiles.json.
                    This is what you want day to day, and what makes the repo
                    usable by someone else without editing any script.

      By value    - pass -SiteUrl and -ClientId explicitly. Useful for one-off
                    sites and for CI.

    The connection is stored in module state, not in an environment variable.
    Environment variables outlive the session that set them and leak between
    unrelated shells, which is how the old scripts ended up connecting to the
    wrong tenant.
.PARAMETER ProfileName
    Name of a profile in config/profiles.json. If omitted and no -SiteUrl is
    given, the store's defaultProfile is used. Aliased to -Profile.
.PARAMETER SiteUrl
    Full site collection URL, e.g. https://contoso.sharepoint.com/sites/team.
.PARAMETER ClientId
    Entra ID application (client) ID registered for interactive login. See
    docs/sandbox/authentication.md for how to create one.
.PARAMETER Interactive
    Force an interactive browser sign-in even if a cached token exists.
.PARAMETER PersistLogin
    Keep the sign-in, so the next run goes on without the browser; also when the
    environment variable O365_PERSIST_LOGIN is 1, which the tool menu sets.
    Remove-O365SavedSignIn removes it.
.PARAMETER PassThru
    Emit the connection object. By default the command is quiet on success.
.EXAMPLE
    Connect-O365
    Connects using the default profile from config/profiles.json.
.EXAMPLE
    Connect-O365 -ProfileName test
    Connects using the 'test' profile.
.EXAMPLE
    Connect-O365 -SiteUrl 'https://contoso.sharepoint.com/sites/hr' -ClientId '1234abcd-...'
    Connects to a site not present in the profile store.
.OUTPUTS
    None by default. With -PassThru, the PnP connection object.
.LINK
    Get-O365Profile
.LINK
    Disconnect-O365
#>
function Connect-O365 {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSReviewUnusedParameter', '',
        Justification = 'commandName and parameterName are required by the ArgumentCompleter signature even when unused.')]
    [CmdletBinding(DefaultParameterSetName = 'Profile')]
    [OutputType([object])]
    param(
        [Parameter(ParameterSetName = 'Profile', Position = 0)]
        [Alias('Profile')]
        [ArgumentCompleter({
                param($commandName, $parameterName, $wordToComplete)
                $store = Get-O365ProfileStore
                @($store.Profiles.Keys) |
                    Where-Object { $_ -like "$wordToComplete*" } |
                    ForEach-Object { [System.Management.Automation.CompletionResult]::new($_) }
            })]
        [string]$ProfileName,

        [Parameter(ParameterSetName = 'Explicit', Mandatory, Position = 0)]
        [ValidatePattern('^https://')]
        [string]$SiteUrl,

        [Parameter(ParameterSetName = 'Explicit', Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ClientId,

        [Parameter()]
        [switch]$Interactive,

        [Parameter()]
        [switch]$PersistLogin,

        [Parameter()]
        [switch]$PassThru
    )

    if ($PSCmdlet.ParameterSetName -eq 'Profile') {
        $store = Get-O365ProfileStore

        if (-not $store.Exists) {
            throw [System.InvalidOperationException]::new(
                (Get-O365String 'Connection.NoProfileStore' $store.Path)
            )
        }

        $resolvedProfile = if ($ProfileName) { $ProfileName } else { $store.DefaultProfile }

        if (-not $resolvedProfile) {
            throw [System.InvalidOperationException]::new(
                (Get-O365String 'Connection.NoDefaultProfile' $store.Path (@($store.Profiles.Keys) -join ', '))
            )
        }

        if (-not $store.Profiles.ContainsKey($resolvedProfile)) {
            throw [System.InvalidOperationException]::new(
                (Get-O365String 'Connection.ProfileUnknown' $resolvedProfile $store.Path (@($store.Profiles.Keys) -join ', '))
            )
        }

        $entry    = $store.Profiles[$resolvedProfile]
        $SiteUrl  = $entry.siteUrl
        $ClientId = $entry.clientId
    }
    else {
        $resolvedProfile = $null
    }

    # After the profile: a mistyped profile name is worth hearing about before
    # being told to install a module.
    Assert-SpoPnPModule

    Write-O365Log (Get-O365String 'Connection.Connecting' $SiteUrl $ClientId) 'Info'

    $connectParams = @{
        Url      = $SiteUrl
        ClientId = $ClientId
    }
    if ($Interactive) {
        $connectParams['Interactive'] = $true
    }

    $persist = $PersistLogin -or $env:O365_PERSIST_LOGIN -eq '1'
    $known = $persist -and @(Get-O365SavedSignIn |
            Where-Object { $_.SiteUrl -eq $SiteUrl -and $_.ClientId -eq $ClientId }).Count -gt 0

    try {
        $reused = $false
        if ($known) {
            # The kept sign-in first, without the browser. The request proves it:
            # a connection can be made that only fails when it is used.
            try {
                Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -ErrorAction Stop
                $null = Get-PnPWeb -ErrorAction Stop
                $reused = $true
                Write-O365Log (Get-O365String 'Connection.Reused') 'Info'
            }
            catch {
                Write-Verbose "The kept sign-in no longer works: $($_.Exception.Message)"
            }
        }

        if (-not $reused) {
            if ($persist) { $connectParams['PersistLogin'] = $true }
            Connect-PnPOnline @connectParams -ErrorAction Stop
            if ($persist -and -not $known) {
                Save-O365SavedSignIn -SignIn (@(Get-O365SavedSignIn) + [pscustomobject]@{ SiteUrl = $SiteUrl; ClientId = $ClientId })
            }
        }
    }
    catch {
        throw [System.InvalidOperationException]::new(
            (Get-O365String 'Connection.Failed' $SiteUrl $_.Exception.Message),
            $_.Exception
        )
    }

    $connection = Get-PnPConnection

    $script:O365State.Connection  = $connection
    $script:O365State.SiteUrl     = $SiteUrl
    $script:O365State.ClientId    = $ClientId
    $script:O365State.ProfileName = $resolvedProfile
    $script:O365State.ConnectedAt = Get-Date

    # Content type configuration read in a previous session may have been
    # changed since; a fresh connection starts with a fresh view of it.
    $script:O365DocumentSetTemplateCache.Clear()

    Write-O365Log (Get-O365String 'Connection.Connected' $SiteUrl) 'Success'

    if ($PassThru) {
        $connection
    }
}
