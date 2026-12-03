<#
.SYNOPSIS
    The text a column of the list gives a field of a Word template.
.DESCRIPTION
    A field such as the number of a meeting is often what a column of the list
    says in every row. This reads that column of the rows of a draft, as text, and
    returns its value: the first one that is not empty, and any other that differs.
    -After keeps only what follows a text, such as the number after the "#" of
    "VS#1234"; a value without that text is returned as it is.

    Get-SpoTemplateDraft makes the draft; New-SpoTemplateDocument -Field writes
    the value into the field.
.PARAMETER Draft
    As Get-SpoTemplateDraft returns it.
.PARAMETER Column
    The column: its heading, or its internal name.
.PARAMETER After
    A text of which only what follows its first occurrence is kept.
.OUTPUTS
    PSCustomObject with Value (the text, or nothing when no row has one), Other
    (the different values that are not Value) and Count (how many rows have one).
.EXAMPLE
    $draft = Get-SpoTemplateDraft -Library Duties -Path ./Minutes.dotx
    (Get-SpoTemplateFieldValue -Draft $draft -Column Session -After '#').Value
.LINK
    Get-SpoTemplateDraft
.LINK
    New-SpoTemplateDocument
#>
function Get-SpoTemplateFieldValue {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        $Draft,

        [Parameter(Mandatory, Position = 1)]
        [ValidateNotNullOrEmpty()]
        [string]$Column,

        [Parameter()]
        [string]$After
    )

    $found = Find-SpoPlaceholderColumn -Name $Column -Column @($Draft.Field)
    if (-not $found -or $found.Ambiguous) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Field.NoColumn' $Column))
    }

    $rich = $found.Name -in @($Draft.RichText)
    $values = [System.Collections.Generic.List[string]]::new()
    foreach ($row in @($Draft.Row)) {
        $property = $row.PSObject.Properties[$found.Name]
        if (-not $property) { continue }

        $text = "$(ConvertTo-SpoCellText -Value $property.Value -Html:$rich)".Trim()
        if ($After) {
            $at = $text.IndexOf($After, [System.StringComparison]::Ordinal)
            if ($at -ge 0) { $text = $text.Substring($at + $After.Length).Trim() }
        }
        if ($text) { $values.Add($text) }
    }

    $different = @($values | Select-Object -Unique)
    [pscustomobject]@{
        PSTypeName = 'Office365Tools.TemplateFieldValue'
        Value      = $(if ($different.Count -gt 0) { $different[0] })
        Other      = @($different | Select-Object -Skip 1)
        Count      = $values.Count
    }
}
