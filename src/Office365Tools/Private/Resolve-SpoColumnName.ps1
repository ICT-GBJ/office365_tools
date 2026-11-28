<#
.SYNOPSIS
    Internal: finds a column of a list by the name someone typed for it.
.DESCRIPTION
    People know a column by its heading; the code works with internal names.
    This accepts either. The internal name is tried first, then the heading,
    both without regard to case.

    A name ending in '*' matches a heading that begins with the rest of it, as
    long as only one does.

    Several columns can share a heading: SharePoint keeps computed copies of
    the title column under the same one. A column in -Prefer wins, and a
    computed copy of the title never wins over a column that holds a value.
.PARAMETER Name
    Internal name or heading.
.PARAMETER Header
    Internal name to heading, as Resolve-SpoListSelection returns it.
.PARAMETER Prefer
    Internal names to choose first when several columns match.
.OUTPUTS
    The internal name, or nothing when no column matches.
.EXAMPLE
    Resolve-SpoColumnName -Name 'Section' -Header $selection.Header
#>
function Resolve-SpoColumnName {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Name,

        [Parameter(Mandatory, Position = 1)]
        [hashtable]$Header,

        [Parameter()]
        [string[]]$Prefer = @()
    )

    $wanted = $Name.Trim()

    $candidates = @($Header.Keys | Where-Object { $_ -ieq $wanted })
    if ($candidates.Count -eq 0) {
        $candidates = @($Header.Keys | Where-Object { "$($Header[$_])".Trim() -ieq $wanted })
    }
    if ($candidates.Count -eq 0 -and $wanted.EndsWith('*')) {
        $start = $wanted.TrimEnd('*')
        $matching = @($Header.Keys | Where-Object { "$($Header[$_])".Trim().StartsWith($start, [System.StringComparison]::OrdinalIgnoreCase) })
        # One heading, however many columns carry it.
        if (@($matching | ForEach-Object { "$($Header[$_])" } | Sort-Object -Unique).Count -eq 1) { $candidates = $matching }
    }

    if ($candidates.Count -eq 0) { return }

    $preferred = @($candidates | Where-Object { $_ -in $Prefer })
    if ($preferred.Count -gt 0) { $candidates = $preferred }

    $values = @($candidates | Where-Object { $_ -notin 'LinkTitle', 'LinkTitle2', 'LinkTitleNoMenu' })
    if ($values.Count -gt 0) { $candidates = $values }

    return @($candidates | Sort-Object)[0]
}
