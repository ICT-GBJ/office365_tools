<#
    Internal: how a repeated block of a Word template deals with numbers such as
    4 and 4.1.

    A block can hold lines for several levels: a heading and its lines for an
    item, then a heading and its lines for a sub-item. Each row is written with
    the lines of its level. A level that has no line for a column another level
    has borrows that line, so no value of a row is left out.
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

# The lines of a block, level by level. -Level names the line each level starts
# at; without it the heading styles say, or else the levels of a numbered list.
function Get-SpoBlockSegment {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        # The template's lines of the block, in order.
        [Parameter(Mandatory)]
        [object[]]$Line,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Level = @()
    )

    $marks = @($Level | Where-Object { $_ })
    if ($marks.Count -eq 0) {
        $by = 'Level'
        $found = @($Line | Where-Object { $null -ne $_.Level })
        if ($found.Count -eq 0) {
            $said = @($Line | Where-Object { $_.Text.Trim() })
            if ($said.Count -gt 0 -and @($said | Where-Object { $null -eq $_.ListLevel }).Count -eq 0) {
                $by = 'ListLevel'
                $found = $said
            }
        }
        $depth = 0
        $marks = @(foreach ($value in @($found | ForEach-Object { $_.$by } | Sort-Object -Unique)) {
                $depth++
                [pscustomobject]@{ Number = $depth; Line = @($found | Where-Object { $_.$by -eq $value })[0].Index }
            })
    }

    $all = @($Line | ForEach-Object { $_.Index })
    if ($marks.Count -lt 2) { return [pscustomobject]@{ Number = 1; Start = $all[0]; Index = $all } }

    $ordered = @($marks | Sort-Object -Property Line)
    $segments = for ($at = 0; $at -lt $ordered.Count; $at++) {
        # What stands before the first level's heading belongs to it.
        $from = if ($at -eq 0) { $all[0] } else { $ordered[$at].Line }
        $to = if ($at -eq $ordered.Count - 1) { $all[-1] } else { $ordered[$at + 1].Line - 1 }
        [pscustomobject]@{
            Number = $ordered[$at].Number
            Start  = $ordered[$at].Line
            Index  = @($all | Where-Object { $_ -ge $from -and $_ -le $to })
        }
    }

    $segments | Sort-Object -Property Number
}

# The columns a mapped line shows.
function Get-SpoLineColumn {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [hashtable]$Mapped,

        [Parameter(Mandatory)]
        [int]$Index
    )

    if (-not $Mapped.ContainsKey($Index) -or $Mapped[$Index].AsIs) { return }
    $Mapped[$Index].Part | Where-Object { $_.Source -eq 'Column' } | ForEach-Object { $_.Column }
}

# The numbers of the lines a row of one level is written with.
function Get-SpoLevelLine {
    [CmdletBinding()]
    [OutputType([int])]
    param(
        [Parameter(Mandatory)]
        [object[]]$Segment,

        [Parameter(Mandatory)]
        [int]$Number,

        # The mapping's lines by their number.
        [Parameter(Mandatory)]
        [hashtable]$Mapped
    )

    $own = @($Segment | Where-Object { $_.Number -eq $Number })[0]
    $lines = [System.Collections.Generic.List[int]]::new()
    $have = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($index in $own.Index) {
        $lines.Add($index)
        foreach ($column in (Get-SpoLineColumn -Mapped $Mapped -Index $index)) { $null = $have.Add($column) }
    }

    foreach ($other in @($Segment | Where-Object { $_.Number -ne $Number })) {
        foreach ($index in $other.Index) {
            $columns = @(Get-SpoLineColumn -Mapped $Mapped -Index $index)
            if (@($columns | Where-Object { -not $have.Contains($_) }).Count -eq 0) { continue }

            # Before the first line that follows it there and is here too.
            $at = $lines.Count
            foreach ($later in @($other.Index | Where-Object { $_ -gt $index })) {
                $wanted = (@(Get-SpoLineColumn -Mapped $Mapped -Index $later) | Sort-Object) -join '|'
                if (-not $wanted) { continue }
                $found = -1
                for ($k = 0; $k -lt $lines.Count; $k++) {
                    if (((@(Get-SpoLineColumn -Mapped $Mapped -Index $lines[$k]) | Sort-Object) -join '|') -eq $wanted) { $found = $k; break }
                }
                if ($found -ge 0) { $at = $found; break }
            }
            $lines.Insert($at, $index)
            foreach ($column in $columns) { $null = $have.Add($column) }
        }
    }

    $lines
}

# The rows of a block in writing order, each with its level. An item that has
# sub-items but no row of its own gets a stand-in, which needs a title.
function Get-SpoBlockRow {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Row,

        [Parameter(Mandatory)]
        $Block,

        [Parameter()]
        [int]$Deepest = 1
    )

    if ($Row.Count -eq 0) { return }

    $by = @($Block.SortBy)
    if ($by.Count -eq 0 -and $Block.LevelBy) { $by = @($Block.LevelBy) }
    $sorted = if ($by.Count -gt 0) { @(Get-SpoSortedRow -Row $Row -By $by) } else { $Row }

    $numbered = @{}
    if ($Block.LevelBy) {
        foreach ($record in $sorted) {
            $number = (Get-SpoWordNumber -Value $record.PSObject.Properties[$Block.LevelBy]?.Value).Number
            if ($number) { $numbered[$number] = $true }
        }
    }

    $position = 0
    foreach ($record in $sorted) {
        $position++
        $level = 1
        $number = ''
        if ($Block.LevelBy) {
            $of = Get-SpoWordNumber -Value $record.PSObject.Properties[$Block.LevelBy]?.Value
            $number = $of.Number
            $level = [Math]::Min($of.Depth, $Deepest)

            $groups = @($number -split '\.')
            for ($depth = 1; $depth -lt $of.Depth -and $depth -lt $Deepest; $depth++) {
                $parent = $groups[0..($depth - 1)] -join '.'
                if ($numbered.ContainsKey($parent)) { continue }
                $numbered[$parent] = $true
                [pscustomobject]@{ Row = $null; Level = $depth; Number = $parent; Position = 0 }
            }
        }

        [pscustomobject]@{ Row = $record; Level = $level; Number = $number; Position = $position }
    }
}
