<#
    What a console still holds of what was typed or pasted. Shared by the
    launcher scripts, which run under Windows PowerShell 5.1, and by the
    PowerShell 7 scripts: plain ASCII and no PowerShell 7 syntax.

    A text of several lines pasted at a question answers it with its first line
    and every question after it with the next. After an answer that is no
    answer, the rest is thrown away, so the question can be asked again.
#>

function Clear-O365PendingInput {
    [CmdletBinding()]
    param()

    # Answers piped in are meant for the questions that follow.
    if ([Console]::IsInputRedirected) { return }

    try {
        # A paste can still be arriving.
        Start-Sleep -Milliseconds 300
        $Host.UI.RawUI.FlushInputBuffer()
    }
    catch {
        Write-Verbose "The console input could not be emptied: $($_.Exception.Message)"
    }
}
