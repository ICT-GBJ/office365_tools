<#
    Internal: whether everything the list holds reaches the document -- where
    each column goes, and what has to be found in the finished PDF. This reads
    the mapping and the list, not what was written, so it can tell when writing
    lost something.
#>

# Which columns the mapping places, which have no place, and the block that
# takes the latter.
function Get-SpoWordPlacement {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Template,

        [Parameter(Mandatory)]
        $Mapping,

        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$Column = @(),

        [Parameter()]
        [hashtable]$Answer = @{},

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Row = @(),

        [Parameter()]
        [string[]]$RichText = @()
    )

    $placed = [System.Collections.Generic.HashSet[string]]::new()
    $best = ''
    $bestScore = -1

    foreach ($section in $Mapping.Section) {
        $there = @($Template.Section | Where-Object { $_.Name -eq $section.Name })[0]
        foreach ($block in ($section.Block | Where-Object { $_.Source -eq 'Rows' })) {
            $pattern = @($there.Line[($block.First - 1)..($block.Last - 1)])
            $columns = 0
            foreach ($line in ($block.Line | Where-Object { -not $_.AsIs })) {
                foreach ($part in ($line.Part | Where-Object { $_.Source -eq 'Column' })) {
                    if ($part.Index -gt @($there.Line[$line.Index - 1].Part).Count) { continue }
                    $null = $placed.Add($part.Column)
                    $columns++
                }
            }
            # The number column is shown by Word where it numbers the headings.
            if ($block.LevelBy) {
                $segments = @(Get-SpoBlockSegment -Line $pattern -Level $block.Level)
                $numbered = @($segments | Where-Object {
                        $heading = $there.Line[$_.Start - 1]
                        $null -ne $heading.ListLevel -and @($block.Line | Where-Object { $_.Index -eq $heading.Index }).Count -gt 0
                    })
                if ($numbered.Count -eq $segments.Count) { $null = $placed.Add($block.LevelBy) }
            }
            # The block that takes the most columns, and of equals the longer.
            $score = 1000 * $columns + $pattern.Count
            if ($score -gt $bestScore) {
                $bestScore = $score
                $best = "$($section.Name)|$($block.First)"
            }
        }
    }

    # A field that takes a column shows it, unless the person typed otherwise.
    $replaced = [System.Collections.Generic.List[string]]::new()
    foreach ($field in ($Mapping.Field | Where-Object { $_.Source -eq 'Column' })) {
        if (@($Template.Field | Where-Object { $_.Name -eq $field.Name }).Count -eq 0) { continue }
        $typed = "$($Answer["Field|$($field.Name)"])"
        if ($typed -and $typed -ne (Get-SpoWordProposal -Field $field -Row $Row -RichText $RichText -DateFormat $Mapping.DateFormat)) {
            $replaced.Add($field.Column)
        }
        else { $null = $placed.Add($field.Column) }
    }

    $gone = @($replaced | Where-Object { -not $placed.Contains($_) })
    [pscustomobject]@{
        Unplaced = @($Column | Where-Object { -not $placed.Contains($_) -and $_ -notin $Mapping.LeftOut -and $_ -notin $gone })
        Replaced = $gone
        Block    = $best
    }
}

# Every value the document has to hold: each line of each column of each row, as
# a reader sees it, however it is laid out there.
function Get-SpoWordExpectedCell {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Row,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [string[]]$Column,

        [Parameter()]
        [string[]]$RichText = @(),

        [Parameter(Mandatory)]
        [string]$DateFormat
    )

    $position = 0
    foreach ($record in $Row) {
        $position++
        foreach ($name in $Column) {
            $property = $record.PSObject.Properties[$name]
            if (-not $property) { continue }
            $html = $name -in $RichText
            $text = ConvertTo-SpoCellText -Value $property.Value -DateFormat $DateFormat -Html:$html

            foreach ($line in ("$text" -split "[`r`n`t]+")) {
                # A bullet or a list number may be drawn by the document itself.
                $said = ($line -replace "^\s*(\u2022|\d+\.)\s+").Trim()
                if ($said) { [pscustomobject]@{ Row = $position; Column = $name; Text = $said } }
            }
        }
    }
}
