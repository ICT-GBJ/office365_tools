<#
.SYNOPSIS
    Lists the fields of a Word template: its content controls that have a title.
.DESCRIPTION
    A field is what a person types into in Word, such as the number or the date of
    a meeting, a place or a name. It has the title the author gave the content
    control, or else its tag. A title that stands in more than one place in the
    document is one field. What is built into Word, such as a table of contents,
    and a control that holds no text, such as a check box or a picture, is none.

    New-SpoTemplateDocument -Field writes into them. Word is not needed.
.PARAMETER Path
    The template or document on this computer, a .dotx or .docx.
    Save-SpoTemplate fetches one.
.OUTPUTS
    PSCustomObject with Name, Kind (text, rich, date or list), Text (what the field
    says in the template, a line break shown as a new line), Mark (what every line
    of it starts with, such as "- ", or nothing) and Count (how often it stands in
    the document).
.EXAMPLE
    Get-SpoTemplateField -Path ./Minutes.dotx | Format-Table Name, Kind, Text
.LINK
    New-SpoTemplateDocument
#>
function Get-SpoTemplateField {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    $document = Read-SpoWordDocument -Path $Path

    foreach ($field in @(Get-SpoWordField -Document $document)) {
        [pscustomobject]@{
            PSTypeName = 'Office365Tools.TemplateField'
            Name       = $field.Name
            Kind       = $field.Kind
            Text       = $field.Text
            Mark       = $field.Mark
            Count      = $field.Control.Count
        }
    }
}
