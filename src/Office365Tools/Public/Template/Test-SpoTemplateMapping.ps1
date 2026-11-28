<#
.SYNOPSIS
    Says what of a mapping no longer fits the template or the list.
.DESCRIPTION
    A mapping is made once and used again. This compares it with the places the
    template has now and the columns the view has now, and returns a finding for
    everything that does not fit:

      Error  the mapping cannot be used as it is: a field, section or column it
             names is gone, a section changed, or its lines do not exist.
      Info   a field of the template the mapping says nothing about. It keeps
             the template's text.

    Nothing returned means everything fits.
.PARAMETER Mapping
    The mapping.
.PARAMETER Place
    The places, as Get-SpoTemplatePlace returns them.
.PARAMETER Column
    The columns, as Get-SpoViewColumn returns them.
.OUTPUTS
    One object per finding: Severity, Kind (Field or Section), Name and Message.
.EXAMPLE
    Test-SpoTemplateMapping -Mapping $mapping -Place $place -Column $column | Where-Object Severity -EQ Error
.LINK
    Read-SpoTemplateMapping
#>
function Test-SpoTemplateMapping {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        $Mapping,

        [Parameter(Mandatory, Position = 1)]
        $Place,

        [Parameter(Mandatory, Position = 2)]
        [object[]]$Column
    )

    $wanted = ConvertTo-SpoTemplateMapping -InputObject $Mapping
    $columns = @($Column | ForEach-Object { $_.Name })

    $finding = {
        param([string]$Severity, [string]$Kind, [string]$Name, [string]$Message)
        [pscustomobject]@{ Severity = $Severity; Kind = $Kind; Name = $Name; Message = $Message }
    }

    foreach ($field in $wanted.Field) {
        if (@($Place.Field | Where-Object { $_.Name -eq $field.Name }).Count -eq 0) {
            & $finding 'Error' 'Field' $field.Name (Get-O365String 'Word.Mapping.FieldGone' $field.Name)
        }
        elseif ($field.Source -eq 'Column' -and $field.Column -notin $columns) {
            & $finding 'Error' 'Field' $field.Name (Get-O365String 'Word.Mapping.ColumnGone' $field.Column $field.Name)
        }
    }

    foreach ($there in $Place.Field) {
        if (@($wanted.Field | Where-Object { $_.Name -eq $there.Name }).Count -eq 0) {
            & $finding 'Info' 'Field' $there.Name (Get-O365String 'Word.Mapping.FieldNew' $there.Name)
        }
    }

    foreach ($section in $wanted.Section) {
        $there = @($Place.Section | Where-Object { $_.Name -eq $section.Name })
        if ($there.Count -eq 0) {
            & $finding 'Error' 'Section' $section.Name (Get-O365String 'Word.Mapping.SectionGone' $section.Name)
            continue
        }
        if ($section.Fingerprint -and $section.Fingerprint -ne $there[0].Fingerprint) {
            & $finding 'Error' 'Section' $section.Name (Get-O365String 'Word.Mapping.SectionChanged' $section.Name)
            continue
        }

        $count = @($there[0].Line).Count
        $taken = @{}
        $broken = @($section.Ask | Where-Object { $_ -lt 1 -or $_ -gt $count }).Count -gt 0

        foreach ($block in $section.Block) {
            if ($block.First -lt 1 -or $block.Last -gt $count -or $block.First -gt $block.Last) { $broken = $true; continue }
            foreach ($index in $block.First..$block.Last) {
                # Two blocks on one line, or a line both repeated and asked for.
                if ($taken.ContainsKey($index) -or $index -in $section.Ask) { $broken = $true }
                $taken[$index] = $true
            }

            $allowed = if ($block.Source -eq 'Rows') { 'Column', 'Keep', 'Empty' } else { 'Ask', 'Keep', 'Empty' }
            foreach ($line in $block.Line) {
                if ($line.Index -lt $block.First -or $line.Index -gt $block.Last) { $broken = $true }
                if (@($line.Part | Where-Object { $_.Index -lt 1 -or $_.Source -notin $allowed }).Count -gt 0) { $broken = $true }
            }
            if (@($block.Level | Where-Object { $_.Line -lt $block.First -or $_.Line -gt $block.Last }).Count -gt 0) { $broken = $true }

            $used = @($block.SortBy) + @($block.LevelBy) +
            @($block.Line | ForEach-Object { $_.Part } | Where-Object { $_.Source -eq 'Column' } | ForEach-Object { $_.Column })
            foreach ($name in ($used | Where-Object { $_ } | Sort-Object -Unique)) {
                if ($name -notin $columns) {
                    & $finding 'Error' 'Section' $section.Name (Get-O365String 'Word.Mapping.ColumnGone' $name $section.Name)
                }
            }
        }

        if ($broken) {
            & $finding 'Error' 'Section' $section.Name (Get-O365String 'Word.Mapping.SectionLines' $section.Name)
        }
    }
}
