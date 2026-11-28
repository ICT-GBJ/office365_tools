<#
.SYNOPSIS
    Proposes what goes into which place of a Word template.
.DESCRIPTION
    A field whose name matches a column -- its heading or internal name,
    whatever the case, spaces and punctuation -- takes that column; every other
    field is asked for. No section is set up: which of its lines repeat is for
    a person to say.

    The result is a starting point to change and to keep with
    Export-SpoTemplateMapping.
.PARAMETER Place
    The places, as Get-SpoTemplatePlace returns them.
.PARAMETER Column
    The columns, as Get-SpoViewColumn returns them.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplateMapping': FileName, DateFormat, Field
    and Section.
.EXAMPLE
    $mapping = Get-SpoTemplateSuggestion -Place (Get-SpoTemplatePlace ./letter.dotx) -Column (Get-SpoViewColumn Duties)
.LINK
    Export-SpoTemplateMapping
#>
function Get-SpoTemplateSuggestion {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        $Place,

        [Parameter(Mandatory, Position = 1)]
        [object[]]$Column
    )

    $plain = { param([string]$Name) ($Name -replace '[^\p{L}\p{Nd}]', '').ToLowerInvariant() }

    $fields = foreach ($field in $Place.Field) {
        $wanted = & $plain $field.Name
        $match = @($Column | Where-Object { (& $plain $_.Heading) -eq $wanted })
        if ($match.Count -eq 0) { $match = @($Column | Where-Object { (& $plain $_.Name) -eq $wanted }) }

        if ($wanted -and $match.Count -gt 0) {
            @{ Name = $field.Name; Source = 'Column'; Column = $match[0].Name }
        }
        else {
            @{ Name = $field.Name; Source = 'Ask' }
        }
    }

    ConvertTo-SpoTemplateMapping -InputObject @{ Field = @($fields) }
}
