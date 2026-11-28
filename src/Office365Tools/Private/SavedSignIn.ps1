<#
    Internal: which sign-ins the tools asked PnP.PowerShell to keep.

    A kept sign-in lets the next tool of the same session go on without the
    browser. PnP holds the token; this list only says which site and application
    it was for, so it can be removed again. It sits with the person's settings,
    and holds no password and no token.
#>

function Get-O365SavedSignInPath {
    [CmdletBinding()]
    [OutputType([string])]
    param()

    Join-Path (Get-O365SettingsFolder) 'signins.json'
}

function Get-O365SavedSignIn {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param()

    $path = Get-O365SavedSignInPath
    if (-not (Test-Path -LiteralPath $path)) { return }

    try {
        $stored = Get-Content -LiteralPath $path -Raw -Encoding utf8 | ConvertFrom-Json
    }
    catch {
        Write-Verbose "Could not read '$path': $($_.Exception.Message)"
        return
    }

    @($stored) | Where-Object { $_.PSObject.Properties['SiteUrl'] -and $_.PSObject.Properties['ClientId'] }
}

# Writes the list; an empty one removes the file.
function Save-O365SavedSignIn {
    [CmdletBinding()]
    param(
        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$SignIn = @()
    )

    $path = Get-O365SavedSignInPath
    if ($SignIn.Count -eq 0) {
        Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue -WhatIf:$false
        return
    }

    $null = New-Item -ItemType Directory -Path (Split-Path -Parent $path) -Force -WhatIf:$false
    ConvertTo-Json -InputObject @($SignIn) | Set-Content -LiteralPath $path -Encoding utf8 -WhatIf:$false
}
