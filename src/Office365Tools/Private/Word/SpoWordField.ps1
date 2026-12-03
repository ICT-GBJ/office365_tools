<#
    Internal: the fields of a Word document, which are its content controls with a
    title: what a person types into, such as the number or the date of a meeting.
    Reading them and writing what they say needs no Word.
#>

# The kind of a content control as far as writing into it goes.
function Get-SpoWordControlKind {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Control
    )

    $ns = Get-SpoWordNamespace -Document $Control.OwnerDocument
    $properties = $Control.SelectSingleNode('w:sdtPr', $ns)
    if (-not $properties) { return 'text' }

    # What is built into Word, such as a table of contents or a cover page, and
    # what holds no text, is not a field.
    if ($properties.SelectSingleNode('w:docPartObj | w:docPartList | w:picture | w:checkbox | w:group | w:citation | w:bibliography | w:equation', $ns)) { return '' }
    if ($properties.SelectSingleNode('w:date', $ns)) { return 'date' }
    if ($properties.SelectSingleNode('w:dropDownList | w:comboBox', $ns)) { return 'list' }
    if ($properties.SelectSingleNode('w:text', $ns)) { return 'text' }
    return 'rich'
}

# The text of a content control, a new line for every line break and paragraph.
function Get-SpoWordControlText {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Control
    )

    $ns = Get-SpoWordNamespace -Document $Control.OwnerDocument
    $content = $Control.SelectSingleNode('w:sdtContent', $ns)
    if (-not $content) { return '' }

    $paragraphs = @($content.SelectNodes('.//w:p', $ns))
    if ($paragraphs.Count -eq 0) { return (Get-SpoWordText -Node $content) }
    return (@($paragraphs | ForEach-Object { Get-SpoWordText -Node $_ }) -join "`n")
}

# The fields of a document, each with the name it has in Word, what it says now,
# the mark that starts every line of it, such as "- ", and the controls that
# hold it: one name may stand on more than one place.
function Get-SpoWordField {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        # The file as Read-SpoWordDocument returns it.
        [Parameter(Mandatory)]
        $Document
    )

    $found = [ordered]@{}
    foreach ($name in @($Document.Part.Keys | Where-Object { $_ -notin 'word/styles.xml', 'word/numbering.xml' })) {
        $ns = Get-SpoWordNamespace -Document $Document.Part[$name]
        foreach ($control in $Document.Part[$name].SelectNodes('//w:sdt', $ns)) {
            $title = $control.SelectSingleNode('w:sdtPr/w:alias/@w:val', $ns)
            if (-not $title -or -not $title.Value) { $title = $control.SelectSingleNode('w:sdtPr/w:tag/@w:val', $ns) }
            if (-not $title -or -not $title.Value) { continue }

            $kind = Get-SpoWordControlKind -Control $control
            if (-not $kind) { continue }

            if (-not $found.Contains($title.Value)) {
                $text = Get-SpoWordControlText -Control $control
                $lines = @($text -split "`n" | Where-Object { $_.Trim() })
                $mark = [regex]::Match(($lines | Select-Object -First 1), '^[-*\u2013\u2022]\s+').Value
                if ($mark -and @($lines | Where-Object { -not $_.StartsWith($mark) }).Count -gt 0) { $mark = '' }

                $found[$title.Value] = [pscustomobject]@{
                    Name    = $title.Value
                    Kind    = $kind
                    Text    = $text
                    Mark    = $mark
                    Control = [System.Collections.Generic.List[object]]::new()
                }
            }
            $found[$title.Value].Control.Add($control)
        }
    }

    $found.Values
}

# Writes a text into every control of a field. A line break in it is one in the
# control. What Word shows as a hint is no hint any more, and what the control
# is tied to is let go, or it would put its data back.
function Edit-SpoWordField {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        # One of what Get-SpoWordField returns.
        [Parameter(Mandatory)]
        $Field,

        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Text
    )

    if (-not $PSCmdlet.ShouldProcess($Field.Name)) { return }

    $said = $Text.Replace("`t", ' ')
    foreach ($control in $Field.Control) {
        $ns = Get-SpoWordNamespace -Document $control.OwnerDocument
        $hint = $control.SelectSingleNode('w:sdtPr/w:showingPlcHdr', $ns)
        foreach ($tie in @($control.SelectNodes('w:sdtPr/w:dataBinding | w:sdtPr/w:showingPlcHdr', $ns))) {
            [void]$tie.ParentNode.RemoveChild($tie)
        }
        # A date that was typed is text until Word reads it again.
        foreach ($date in @($control.SelectNodes('w:sdtPr/w:date/@w:fullDate', $ns))) {
            [void]$date.OwnerElement.Attributes.Remove($date)
        }

        $content = $control.SelectSingleNode('w:sdtContent', $ns)
        if (-not $content) { continue }

        # What was typed does not look like the hint it replaces.
        if ($hint) {
            foreach ($style in @($content.SelectNodes(".//w:rPr/w:rStyle[@w:val='PlaceholderText']", $ns))) {
                [void]$style.ParentNode.RemoveChild($style)
            }
        }

        # Lines of their own: the first paragraph says it, the others go.
        $paragraphs = @($content.SelectNodes('w:p', $ns))
        if ($paragraphs.Count -gt 0) {
            Edit-SpoWordContent -Node $paragraphs[0] -Piece @([pscustomobject]@{ Text = $said })
            foreach ($other in $paragraphs | Select-Object -Skip 1) { [void]$content.RemoveChild($other) }
        }
        else {
            Edit-SpoWordContent -Node $content -Piece @([pscustomobject]@{ Text = $said })
        }
    }
}
