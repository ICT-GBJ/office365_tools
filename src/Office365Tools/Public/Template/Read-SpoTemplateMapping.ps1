<#
.SYNOPSIS
    Reads a mapping kept in a file.
.DESCRIPTION
    Reads the XML Export-SpoTemplateMapping writes. Whether it still fits the
    template and the list is for Test-SpoTemplateMapping to say.
.PARAMETER Path
    The file.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplateMapping'.
.EXAMPLE
    $mapping = Read-SpoTemplateMapping -Path ./letter.xml
.LINK
    Export-SpoTemplateMapping
#>
function Read-SpoTemplateMapping {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    $full = (Resolve-Path -LiteralPath $Path).Path

    try {
        $document = [System.Xml.XmlDocument]::new()
        $document.XmlResolver = $null
        $document.Load($full)
        $root = $document.DocumentElement
        if ($root.Name -ne 'TemplateMapping' -or $root.GetAttribute('version') -ne '1') {
            throw [System.IO.InvalidDataException]::new((Get-O365String 'Word.Mapping.NotMapping'))
        }

        $true_ = { param($Element, [string]$Name) $Element.GetAttribute($Name) -eq 'true' }

        $fields = @(foreach ($field in $root.SelectNodes('Field')) {
                @{ Name = $field.GetAttribute('name'); Source = $field.GetAttribute('source'); Column = $field.GetAttribute('column'); Confirm = (& $true_ $field 'confirm') }
            })
        $sections = @(foreach ($section in $root.SelectNodes('Section')) {
                $blocks = @(foreach ($block in $section.SelectNodes('Block')) {
                        $lines = @(foreach ($line in $block.SelectNodes('Line')) {
                                @{
                                    Index = [int]$line.GetAttribute('index')
                                    AsIs  = & $true_ $line 'asIs'
                                    Part  = @(foreach ($part in $line.SelectNodes('Part')) {
                                            @{ Index = [int]$part.GetAttribute('index'); Source = $part.GetAttribute('source'); Column = $part.GetAttribute('column') }
                                        })
                                }
                            })
                        @{
                            First   = [int]$block.GetAttribute('first')
                            Last    = [int]$block.GetAttribute('last')
                            Source  = $block.GetAttribute('source')
                            LevelBy = $block.GetAttribute('levelBy')
                            SortBy  = @(foreach ($sort in $block.SelectNodes('SortBy')) { $sort.GetAttribute('column') })
                            Level   = @(foreach ($level in $block.SelectNodes('Level')) {
                                    @{ Number = [int]$level.GetAttribute('number'); Line = [int]$level.GetAttribute('line') }
                                })
                            Line    = $lines
                        }
                    })
                @{
                    Name        = $section.GetAttribute('name')
                    Fingerprint = $section.GetAttribute('fingerprint')
                    Ask         = @($section.GetAttribute('ask') -split ',' | Where-Object { $_.Trim() } | ForEach-Object { [int]$_ })
                    Block       = $blocks
                }
            })

        ConvertTo-SpoTemplateMapping -InputObject @{
            FileName   = $root.GetAttribute('fileName')
            DateFormat = $root.GetAttribute('dateFormat')
            LeftOut    = @(foreach ($column in $root.SelectNodes('LeftOut')) { $column.GetAttribute('column') })
            ListAtEnd  = & $true_ $root 'listAtEnd'
            Field      = $fields
            Section    = $sections
        }
    }
    catch {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Mapping.Unreadable' $full $_.Exception.Message), $_.Exception)
    }
}
