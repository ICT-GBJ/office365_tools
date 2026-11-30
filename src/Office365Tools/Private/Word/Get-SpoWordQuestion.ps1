<#
    Internal: what a mapping asks of a person each time, and the values it can
    propose from the list.
#>

# What a field proposes: its column's value, every different one on its own
# line, or today. Nothing for a field that takes neither.
function Get-SpoWordProposal {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        $Field,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Row = @(),

        [Parameter()]
        [string[]]$RichText = @(),

        [Parameter(Mandatory)]
        [string]$DateFormat
    )

    if ($Field.Source -eq 'Today') { return (Get-Date).ToString($DateFormat) }
    if ($Field.Source -ne 'Column') { return '' }

    $values = foreach ($record in $Row) {
        $property = $record.PSObject.Properties[$Field.Column]
        if (-not $property) { continue }
        "$(ConvertTo-SpoCellText -Value $property.Value -DateFormat $DateFormat -Html:($Field.Column -in $RichText))".Trim()
    }

    return (@($values | Where-Object { $_ } | Select-Object -Unique) -join "`n")
}

# What each field is to say: the answer, or else what the list proposes. A field
# that is not here keeps the template's text.
function Get-SpoWordFieldValue {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        $Mapping,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Row = @(),

        [Parameter()]
        [string[]]$RichText = @(),

        [Parameter()]
        [hashtable]$Answer = @{}
    )

    $value = @{}
    foreach ($field in $Mapping.Field) {
        if ($field.Source -eq 'Keep') { continue }

        $text = "$($Answer["Field|$($field.Name)"])"
        if (-not $text) {
            $text = Get-SpoWordProposal -Field $field -Row $Row -RichText $RichText -DateFormat $Mapping.DateFormat
        }
        if ($text) { $value[$field.Name] = $text }
    }

    return $value
}

# The questions of one run: Id, Label, Default (the template's text), Value
# (what the list proposes) and MultiLine.
function Get-SpoWordQuestion {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Template,

        [Parameter(Mandatory)]
        $Mapping,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Row = @(),

        [Parameter()]
        [string[]]$RichText = @()
    )

    $ask = {
        param([string]$Id, [string]$Label, [string]$Default, [string]$Value, [bool]$MultiLine)
        [pscustomobject]@{ Id = $Id; Label = $Label; Default = $Default; Value = $Value; MultiLine = $MultiLine }
    }

    foreach ($there in $Template.Field) {
        $field = @($Mapping.Field | Where-Object { $_.Name -eq $there.Name })
        if ($field.Count -eq 0) { continue }
        if ($field[0].Source -ne 'Ask' -and -not $field[0].Confirm) { continue }

        $proposal = Get-SpoWordProposal -Field $field[0] -Row $Row -RichText $RichText -DateFormat $Mapping.DateFormat
        & $ask "Field|$($field[0].Name)" $there.Name $there.Text $proposal $there.MultiLine
    }

    foreach ($section in $Mapping.Section) {
        $there = @($Template.Section | Where-Object { $_.Name -eq $section.Name })[0]

        foreach ($index in ($section.Ask | Sort-Object)) {
            $line = $there.Line[$index - 1]
            $parts = @(1..$line.Part.Count | Where-Object { $line.Part[$_ - 1].Trim() })
            if ($parts.Count -eq 0) { $parts = @(1) }

            # Named by the heading it is or stands under, as Word shows it.
            $above = @($there.Line | Where-Object { $null -ne $_.Level -and $_.Index -le $index }) | Select-Object -Last 1
            $where = if (-not $above) { Get-O365String 'Word.Question.Line' $section.Name $index }
            elseif ($above.Index -eq $index) { Get-O365String 'Word.Question.Heading' $section.Name "$($above.Label)".Trim() }
            else { Get-O365String 'Word.Question.Under' $section.Name "$($above.Label) $($above.Text)".Trim() }

            foreach ($part in $parts) {
                $label = if ($line.Part.Count -gt 1) { Get-O365String 'Word.Question.Part' $where $part } else { $where }
                & $ask "Line|$($section.Name)|$index|$part" $label $line.Part[$part - 1] '' $false
            }
        }

        foreach ($block in ($section.Block | Where-Object { $_.Source -eq 'Rows' -and $_.LevelBy })) {
            $segments = @(Get-SpoBlockSegment -Line $there.Line[($block.First - 1)..($block.Last - 1)] -Level $block.Level)
            $deepest = @($segments)[-1].Number
            foreach ($missing in @(Get-SpoBlockRow -Row $Row -Block $block -Deepest $deepest | Where-Object { $null -eq $_.Row })) {
                & $ask "Parent|$($section.Name)|$($block.First)|$($missing.Number)" (Get-O365String 'Word.Question.Parent' $missing.Number) '' '' $false
            }
        }
    }
}
