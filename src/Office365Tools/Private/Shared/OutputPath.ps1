<#
    Where the tools may write. Shared by the launcher scripts, which run under
    Windows PowerShell 5.1, and by the PowerShell 7 scripts: plain ASCII and no
    PowerShell 7 syntax.

    What a tool writes holds what a list holds. Nobody should be able to hand a
    copy of the program, or a folder of it, to someone for help and give that
    away with it.
#>

# The copy of the tools that holds -Path, or nothing. A copy is a checkout
# (.git), any folder holding the module -- which covers a release the launcher
# fetched and a ZIP of the source someone extracted -- or the launcher's cache.
function Get-O365ToolFolder {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    # Relative to the folder PowerShell is in, which is not always the folder
    # the process is in.
    $current = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $current = [System.IO.Path]::GetFullPath($current)

    if ($env:LOCALAPPDATA) {
        $cache = Join-Path $env:LOCALAPPDATA 'office365_tools'
        $separator = [string][System.IO.Path]::DirectorySeparatorChar
        $inside = ($current.TrimEnd($separator) + $separator).StartsWith($cache + $separator, [System.StringComparison]::OrdinalIgnoreCase)
        if ($inside) { return $cache }
    }

    while ($current) {
        $module = Join-Path (Join-Path (Join-Path $current 'src') 'Office365Tools') 'Office365Tools.psd1'
        if ((Test-Path -LiteralPath (Join-Path $current '.git')) -or (Test-Path -LiteralPath $module)) {
            return $current
        }
        $current = [System.IO.Path]::GetDirectoryName($current)
    }
}

# Where exports and reports go unless somebody names another place.
# O365_REPORT_FOLDER overrides it, which the tests use.
function Get-O365ReportFolder {
    if ($env:O365_REPORT_FOLDER) { return $env:O365_REPORT_FOLDER }

    $documents = [Environment]::GetFolderPath('MyDocuments')
    if (-not $documents) { $documents = Join-Path $HOME 'Documents' }

    return (Join-Path (Join-Path $documents 'Office365-Tools') 'Reports')
}
