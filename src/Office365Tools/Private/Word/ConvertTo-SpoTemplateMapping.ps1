<#
.SYNOPSIS
    Internal: a mapping with every property it can have.
.DESCRIPTION
    A mapping says what goes into which place of a Word template. It can come
    from a file, from the tool's questions or be written by hand, with only the
    properties that matter. This fills in the rest, so that everything reading a
    mapping can rely on its shape, and refuses a choice that does not exist.

    Mapping
      FileName    pattern for the name of the file: {template}, {today},
                  {today:format} and {name of a field}
      DateFormat  how dates are written
      LeftOut     columns of the list that are not to be in the document. Every
                  other column is: where the mapping places it, or else below
                  its row
      ListAtEnd   the rows are meant to go at the end of the document
      Field       Name, Source (Keep, Ask, Column, Today), Column, Confirm
      Section     Name, Fingerprint, Ask (numbers of lines to ask for), Block
        Block     First, Last, Source (Rows, Typed), SortBy, LevelBy,
                  Level (Number, Line), Line
          Line    Index, AsIs, Part
            Part  Index, Source (Column, Keep, Empty, Ask), Column

    Lines and parts are counted from 1.
.PARAMETER InputObject
    The mapping, or the beginning of one.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplateMapping'.
.EXAMPLE
    $mapping = ConvertTo-SpoTemplateMapping -InputObject @{ Field = @(@{ Name = 'Day'; Source = 'Today' }) }
#>
function ConvertTo-SpoTemplateMapping {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        $InputObject
    )

    # A property of an object, or an entry of a hashtable.
    $get = {
        param($Of, [string]$Name)
        if ($Of -is [System.Collections.IDictionary]) { return $Of[$Name] }
        $property = $Of.PSObject.Properties[$Name]
        if ($property) { return $property.Value }
    }
    $many = { param($Of, [string]$Name) @(& $get $Of $Name | Where-Object { $null -ne $_ }) }
    $choice = {
        param($Of, [string[]]$Allowed, [string]$Default)
        $value = "$(& $get $Of 'Source')"
        if (-not $value) { return $Default }
        $known = @($Allowed | Where-Object { $_ -eq $value })
        if ($known.Count -eq 0) {
            throw [System.InvalidOperationException]::new((Get-O365String 'Word.Mapping.Source' $value ($Allowed -join ', ')))
        }
        return $known[0]
    }

    $fields = @(foreach ($field in (& $many $InputObject 'Field')) {
            [pscustomobject]@{
                Name    = "$(& $get $field 'Name')"
                Source  = & $choice $field 'Keep', 'Ask', 'Column', 'Today' 'Keep'
                Column  = "$(& $get $field 'Column')"
                Confirm = [bool](& $get $field 'Confirm')
            }
        })

    $sections = @(foreach ($section in (& $many $InputObject 'Section')) {
            $blocks = @(foreach ($block in (& $many $section 'Block')) {
                    $source = & $choice $block 'Rows', 'Typed' 'Rows'
                    $lines = @(foreach ($line in (& $many $block 'Line')) {
                            [pscustomobject]@{
                                Index = [int](& $get $line 'Index')
                                AsIs  = [bool](& $get $line 'AsIs')
                                Part  = @(foreach ($part in (& $many $line 'Part')) {
                                        [pscustomobject]@{
                                            Index  = [int](& $get $part 'Index')
                                            Source = & $choice $part 'Column', 'Keep', 'Empty', 'Ask' 'Keep'
                                            Column = "$(& $get $part 'Column')"
                                        }
                                    })
                            }
                        })
                    [pscustomobject]@{
                        First   = [int](& $get $block 'First')
                        Last    = [int](& $get $block 'Last')
                        Source  = $source
                        SortBy  = @(& $many $block 'SortBy' | ForEach-Object { "$_" } | Where-Object { $_ })
                        LevelBy = "$(& $get $block 'LevelBy')"
                        Level   = @(foreach ($level in (& $many $block 'Level')) {
                                [pscustomobject]@{ Number = [int](& $get $level 'Number'); Line = [int](& $get $level 'Line') }
                            })
                        Line    = $lines
                    }
                })
            [pscustomobject]@{
                Name        = "$(& $get $section 'Name')"
                Fingerprint = "$(& $get $section 'Fingerprint')"
                Ask         = @(& $many $section 'Ask' | ForEach-Object { [int]$_ })
                Block       = $blocks
            }
        })

    $fileName = "$(& $get $InputObject 'FileName')"
    $dateFormat = "$(& $get $InputObject 'DateFormat')"

    [pscustomobject]@{
        PSTypeName = 'Office365Tools.TemplateMapping'
        FileName   = $(if ($fileName) { $fileName } else { '{template} {today:yyyy-MM-dd}' })
        DateFormat = $(if ($dateFormat) { $dateFormat } else { [cultureinfo]::CurrentCulture.DateTimeFormat.ShortDatePattern })
        LeftOut    = @(& $many $InputObject 'LeftOut' | ForEach-Object { "$_" } | Where-Object { $_ })
        ListAtEnd  = [bool](& $get $InputObject 'ListAtEnd')
        Field      = $fields
        Section    = $sections
    }
}
