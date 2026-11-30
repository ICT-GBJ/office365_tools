<#
.SYNOPSIS
    Lists the places of a Word template that can be filled.
.DESCRIPTION
    A template says itself what can be filled in it:

      Field    a content control, known by its title (or else its tag). Insert
               one in Word on the Developer tab and give it a title.
      Section  a bookmark, with the lines it spans: paragraphs, or the rows of
               a table. Insert one in Word with Insert, Bookmark.

    Each line of a section has parts: what its tab stops separate, or the cells
    of a row. Level is that of a heading style (1 for a first-level heading),
    ListLevel that of a numbered paragraph, and Label the number Word shows in
    front of it, such as '4.1'.

    Word is not needed, and nothing is changed.
.PARAMETER Path
    The template, a .dotx or .docx on this computer. Save-SpoTemplate fetches
    one from SharePoint.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplatePlace': Path, Field (Name, Kind, Text,
    MultiLine, Count) and Section (Name, Fingerprint and Line: Index, Kind,
    Style, Level, ListLevel, Label, Text, Part).
.EXAMPLE
    (Get-SpoTemplatePlace -Path ./letter.dotx).Field
.EXAMPLE
    (Get-SpoTemplatePlace -Path ./letter.dotx).Section[0].Line | Format-Table Index, Style, Text
.LINK
    Save-SpoTemplate
#>
function Get-SpoTemplatePlace {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    $template = Read-SpoWordTemplate -Path $Path

    [pscustomobject]@{
        PSTypeName = 'Office365Tools.TemplatePlace'
        Path       = $template.Path
        Field      = @($template.Field | ForEach-Object {
                [pscustomobject]@{ Name = $_.Name; Kind = $_.Kind; Text = $_.Text; MultiLine = $_.MultiLine; Count = $_.Node.Count }
            })
        Section    = @($template.Section | ForEach-Object {
                [pscustomobject]@{
                    Name        = $_.Name
                    Fingerprint = $_.Fingerprint
                    Line        = @($_.Line | Select-Object -Property Index, Kind, Style, Level, ListLevel, Label, Text, Part)
                }
            })
    }
}
