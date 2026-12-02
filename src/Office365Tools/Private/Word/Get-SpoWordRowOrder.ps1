<#
    Internal: the order the rows of a list are written in, and how deep each one
    is, from numbers such as 4 and 4.1.
#>

# The number a value begins with, such as 4 or 4.1, and how deep it is.
function Get-SpoWordNumber {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        $Value
    )

    $match = [regex]::Match("$(ConvertTo-SpoCellText -Value $Value)", '\d+(\.\d+)*')
    if (-not $match.Success) { return [pscustomobject]@{ Number = ''; Depth = 1 } }

    $groups = @($match.Value -split '\.' | ForEach-Object { $_.TrimStart('0') -replace '^$', '0' })
    [pscustomobject]@{ Number = $groups -join '.'; Depth = $groups.Count }
}

# The rows of a block in writing order, each with its level: those that hold a
# value in the columns it asks for, sorted by the columns the block names, or
# else by its numbers, or else as they come. An item that has sub-items but no
# row of its own gets a stand-in, which needs a title.
function Get-SpoWordRowOrder {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Row,

        # The column with the numbers, or nothing for one level.
        [Parameter()]
        [string]$LevelBy,

        [Parameter()]
        [string[]]$SortBy = @(),

        # How many levels the block has.
        [Parameter()]
        [int]$Deepest = 1,

        # Columns that have to hold a value, or the row is not written.
        [Parameter()]
        [string[]]$Where = @(),

        [Parameter()]
        [string[]]$RichText = @(),

        [Parameter()]
        [string]$DateFormat = 'yyyy-MM-dd'
    )

    if ($Row.Count -eq 0) { return }

    # A row keeps its position in the list, whatever the order it is written in.
    $position = @{}
    for ($i = 0; $i -lt $Row.Count; $i++) { $position[$Row[$i]] = $i + 1 }

    $by = @($SortBy | Where-Object { $_ })
    if ($by.Count -eq 0 -and $LevelBy) { $by = @($LevelBy) }
    $sorted = if ($by.Count -gt 0) { @(Get-SpoSortedRow -Row $Row -By $by) } else { $Row }

    $needed = @($Where | Where-Object { $_ })
    if ($needed.Count -gt 0) {
        $sorted = @($sorted | Where-Object {
                $record = $_
                @($needed | Where-Object { -not (Get-SpoWordValue -Record $record -Column $_ -DateFormat $DateFormat -RichText $RichText).Text }).Count -eq 0
            })
    }

    $number = { param($Record) (Get-SpoWordNumber -Value $Record.PSObject.Properties[$LevelBy]?.Value).Number }
    $numbered = @{}
    if ($LevelBy) {
        foreach ($record in $sorted) {
            $own = & $number $record
            if ($own) { $numbered[$own] = $true }
        }
    }

    foreach ($record in $sorted) {
        $level = 1
        $own = ''
        if ($LevelBy) {
            $own = & $number $record
            $groups = @($own -split '\.')
            if ($own) { $level = [Math]::Min($groups.Count, [Math]::Max(1, $Deepest)) }

            for ($depth = 1; $depth -lt $groups.Count -and $depth -lt $Deepest; $depth++) {
                $parent = $groups[0..($depth - 1)] -join '.'
                if ($numbered.ContainsKey($parent)) { continue }
                $numbered[$parent] = $true
                [pscustomobject]@{ Row = $null; Level = $depth; Number = $parent; Position = 0 }
            }
        }

        [pscustomobject]@{ Row = $record; Level = $level; Number = $own; Position = $position[$record] }
    }
}
