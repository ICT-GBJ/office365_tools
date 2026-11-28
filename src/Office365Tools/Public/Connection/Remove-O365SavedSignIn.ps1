<#
.SYNOPSIS
    Removes the sign-ins the tools kept for a session.
.DESCRIPTION
    The tool menu keeps a sign-in so the next tool goes on without the browser
    (Connect-O365 -PersistLogin), and removes it when the menu is closed. This is
    that removal, and also what to run after a window was closed some other way.

    PnP.PowerShell can only remove the sign-in of a connection, so each is
    connected to first. One that cannot be removed is said, and kept in the list
    for next time.
.EXAMPLE
    Remove-O365SavedSignIn
.LINK
    Connect-O365
#>
function Remove-O365SavedSignIn {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    param()

    $saved = @(Get-O365SavedSignIn)
    if ($saved.Count -eq 0) { return }

    Assert-SpoPnPModule

    $kept = [System.Collections.Generic.List[object]]::new()
    foreach ($signIn in $saved) {
        if (-not $PSCmdlet.ShouldProcess($signIn.SiteUrl, (Get-O365String 'Connection.SavedRemoveAction'))) {
            $kept.Add($signIn)
            continue
        }

        try {
            Connect-PnPOnline -Url $signIn.SiteUrl -ClientId $signIn.ClientId -ErrorAction Stop
            Disconnect-PnPOnline -ClearPersistedLogin -ErrorAction Stop
            Write-O365Log (Get-O365String 'Connection.SavedRemoved' $signIn.SiteUrl) 'Info'
        }
        catch {
            Write-O365Log (Get-O365String 'Connection.SavedKept' $signIn.SiteUrl $_.Exception.Message) 'Warning'
            $kept.Add($signIn)
        }
    }

    if (-not $WhatIfPreference) { Save-O365SavedSignIn -SignIn $kept.ToArray() }
}
