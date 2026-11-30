<#
.SYNOPSIS
    Internal: reads a Word template and finds what in it can be filled.
.DESCRIPTION
    Nothing here knows what a template is about. It finds two kinds of places,
    by what Word itself calls them:

      Field    a content control, known by its title (or else its tag). Every
               control with the same name is one field. Headers and footers
               count too.
      Section  a bookmark in the body, with the lines it spans: paragraphs, or
               the rows of a table. Hidden bookmarks, whose name begins with an
               underscore, are left out.

    A line's parts are what its tab stops separate, or the cells of a row. Its
    level is that of a heading style, its list level that of a numbered
    paragraph, and its label the number Word shows in front of it.

    No Word is needed: a .docx or .dotx is a ZIP of XML.
.PARAMETER Path
    The template, a .dotx or .docx.
.OUTPUTS
    PSCustomObject with Path, Part (the XML documents by their name in the ZIP),
    Namespace, Style, Field and Section. Fields and lines carry their XML nodes.
.EXAMPLE
    $template = Read-SpoWordTemplate -Path $file
#>
function Read-SpoWordTemplate {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $full = (Resolve-Path -LiteralPath $Path).Path
    $notWord = { param($Cause) [System.InvalidOperationException]::new((Get-O365String 'Word.Template.NotWord' $full), $Cause) }
    if ([System.IO.Path]::GetExtension($full) -notin '.dotx', '.docx') { throw (& $notWord $null) }

    $parts = [ordered]@{}
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($full)
        try {
            # The body first, so a field is shown as the body has it.
            $names = @($zip.Entries | ForEach-Object { $_.FullName } |
                    Where-Object { $_ -match '^word/(document|styles|numbering|header\d*|footer\d*)\.xml$' } |
                    Sort-Object { $_ -ne 'word/document.xml' }, { $_ })
            if ('word/document.xml' -notin $names) { throw [System.IO.InvalidDataException]::new('word/document.xml') }

            foreach ($name in $names) {
                $reader = [System.IO.StreamReader]::new($zip.GetEntry($name).Open(), [System.Text.Encoding]::UTF8)
                try {
                    $xml = [System.Xml.XmlDocument]::new()
                    # Nothing in a file may make this read another one.
                    $xml.XmlResolver = $null
                    $xml.PreserveWhitespace = $true
                    $xml.LoadXml($reader.ReadToEnd())
                    $parts[$name] = $xml
                }
                finally { $reader.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    catch [System.IO.InvalidDataException] { throw (& $notWord $_.Exception) }
    catch [System.Xml.XmlException] { throw (& $notWord $_.Exception) }

    $document = $parts['word/document.xml']
    $ns = Get-SpoWordNamespace -Document $document
    $styles = if ($parts.Contains('word/styles.xml')) { Get-SpoWordStyleTable -Document $parts['word/styles.xml'] } else { @{} }
    $labels = Get-SpoWordListLabel -Document $document -Numbering $parts['word/numbering.xml'] -Style $styles

    [pscustomobject]@{
        Path      = $full
        Part      = $parts
        Namespace = $ns
        Style     = $styles
        Field     = @(Get-SpoWordField -Part $parts)
        Section   = @(Get-SpoWordSection -Document $document -Style $styles -Label $labels)
    }
}

# What each paragraph style says about a paragraph's place in the document,
# its own settings or else those of the style it is based on.
function Get-SpoWordStyleTable {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlDocument]$Document
    )

    $ns = Get-SpoWordNamespace -Document $Document
    $own = @{}
    foreach ($style in $Document.SelectNodes('//w:style', $ns)) {
        $id = $style.GetAttribute('styleId', $script:SpoWordNamespace)
        $value = {
            param([string]$XPath)
            $node = $style.SelectSingleNode($XPath, $ns)
            if ($node) { $node.GetAttribute('val', $script:SpoWordNamespace) }
        }
        $own[$id] = @{
            Name    = & $value 'w:name'
            BasedOn = & $value 'w:basedOn'
            Outline = & $value 'w:pPr/w:outlineLvl'
            Number  = & $value 'w:pPr/w:numPr/w:numId'
            Indent  = & $value 'w:pPr/w:numPr/w:ilvl'
        }
    }

    $table = @{}
    foreach ($id in $own.Keys) {
        $found = @{ Name = $own[$id].Name; Outline = $null; Number = $null; Indent = $null }
        $at = $id
        # A style based on itself, directly or not, ends the search.
        for ($depth = 0; $at -and $own.ContainsKey($at) -and $depth -lt 20; $depth++) {
            foreach ($key in 'Outline', 'Number', 'Indent') {
                if ($null -eq $found[$key]) { $found[$key] = $own[$at][$key] }
            }
            $at = $own[$at].BasedOn
        }
        $table[$id] = [pscustomobject]$found
    }

    return $table
}

# The content controls of every part, one field for each name.
function Get-SpoWordField {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Collections.IDictionary]$Part
    )

    $fields = [ordered]@{}
    foreach ($name in $Part.Keys) {
        if ($name -in 'word/styles.xml', 'word/numbering.xml') { continue }
        $ns = Get-SpoWordNamespace -Document $Part[$name]

        foreach ($control in $Part[$name].SelectNodes('//w:sdt', $ns)) {
            $properties = $control.SelectSingleNode('w:sdtPr', $ns)
            $content = $control.SelectSingleNode('w:sdtContent', $ns)
            if (-not $properties -or -not $content) { continue }
            # A table of contents, a repeating section and a control around
            # other controls are not one value.
            if (@($properties.ChildNodes | Where-Object { $_.LocalName -in 'docPartObj', 'docPartList', 'repeatingSection', 'repeatingSectionItem' }).Count -gt 0) { continue }
            if ($content.SelectSingleNode('.//w:sdt', $ns)) { continue }

            $title = $properties.SelectSingleNode('w:alias/@w:val', $ns)
            if (-not $title -or -not $title.Value) { $title = $properties.SelectSingleNode('w:tag/@w:val', $ns) }
            if (-not $title -or -not $title.Value) { continue }
            $key = $title.Value.ToLowerInvariant()

            $paragraphs = @($content.SelectNodes('.//w:p', $ns))
            if (-not $fields.Contains($key)) {
                $text = if ($paragraphs.Count -gt 0) {
                    @($paragraphs | ForEach-Object { Get-SpoWordText -Node $_ }) -join "`n"
                }
                else { Get-SpoWordText -Node $content }
                $plain = $properties.SelectSingleNode('w:text', $ns)

                $fields[$key] = [pscustomobject]@{
                    Name      = $title.Value
                    Kind      = $(if ($properties.SelectSingleNode('w:date', $ns)) { 'Date' } else { 'Text' })
                    Text      = $text
                    MultiLine = [bool]($paragraphs.Count -gt 1 -or $properties.SelectSingleNode('w:richText', $ns) -or
                        ($plain -and $plain.GetAttribute('multiLine', $script:SpoWordNamespace) -in '1', 'true', 'on'))
                    Part      = [System.Collections.Generic.List[string]]::new()
                    Node      = [System.Collections.Generic.List[object]]::new()
                }
            }
            $fields[$key].Node.Add($control)
            $fields[$key].Part.Add($name)
        }
    }

    $fields.Values
}

# The nearest element of one of the names that holds a node, or is it.
function Find-SpoWordAncestor {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter()]
        [AllowNull()]
        $Node,

        [Parameter(Mandatory)]
        [string]$Name
    )

    while ($Node -is [System.Xml.XmlElement]) {
        if ($Node.LocalName -eq $Name -and $Node.NamespaceURI -eq $script:SpoWordNamespace) { return $Node }
        $Node = $Node.ParentNode
    }
}

# The next or previous element of one of the names beside a node.
function Find-SpoWordSibling {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter()]
        [AllowNull()]
        $Node,

        [Parameter(Mandatory)]
        [string[]]$Name,

        [Parameter()]
        [switch]$Previous
    )

    while ($Node) {
        $Node = if ($Previous) { $Node.PreviousSibling } else { $Node.NextSibling }
        if ($Node -is [System.Xml.XmlElement] -and $Node.LocalName -in $Name) { return $Node }
    }
}

# The rows or paragraphs a bookmark spans.
function Get-SpoWordSpan {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Start,

        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$End
    )

    $first = Find-SpoWordAncestor -Node $Start -Name 'p'
    $last = Find-SpoWordAncestor -Node $End -Name 'p'

    # A bookmark that stands between blocks, and not inside a paragraph.
    if (-not $first) { $first = Find-SpoWordSibling -Node $Start -Name 'p', 'tr' }
    if (-not $last) {
        $last = Find-SpoWordSibling -Node $End -Name 'p', 'tr' -Previous
    }
    if (-not $first) { return }
    if (-not $last) { $last = $first }

    # Word ends a selection of whole paragraphs at the start of the next one.
    if ($last -ne $first -and $last.LocalName -eq 'p' -and $End.ParentNode -eq $last) {
        $before = $End.PreviousSibling
        while ($before -and $before.LocalName -ne 'r' -and $before.LocalName -ne 'hyperlink') { $before = $before.PreviousSibling }
        if (-not $before) {
            $previous = Find-SpoWordSibling -Node $last -Name 'p' -Previous
            if ($previous) { $last = $previous }
        }
    }

    # Rows: the bookmark stands among them, or runs from one cell into another.
    $firstRow = if ($first.LocalName -eq 'tr') { $first } else { Find-SpoWordAncestor -Node $first -Name 'tr' }
    $lastRow = if ($last.LocalName -eq 'tr') { $last } else { Find-SpoWordAncestor -Node $last -Name 'tr' }
    $rows = $firstRow -and $lastRow -and $firstRow.ParentNode -eq $lastRow.ParentNode -and (
        $first.LocalName -eq 'tr' -or $Start.HasAttribute('colFirst', $script:SpoWordNamespace) -or
        (Find-SpoWordAncestor -Node $first -Name 'tc') -ne (Find-SpoWordAncestor -Node $last -Name 'tc'))

    if ($rows) {
        for ($row = $firstRow; $row; $row = Find-SpoWordSibling -Node $row -Name 'tr') {
            $row
            if ($row -eq $lastRow) { break }
        }
        return
    }

    for ($paragraph = $first; $paragraph; $paragraph = Find-SpoWordSibling -Node $paragraph -Name 'p', 'tbl') {
        if ($paragraph.LocalName -eq 'p') { $paragraph }
        if ($paragraph -eq $last) { break }
    }
}

# The bookmarks of the body, each with its lines.
function Get-SpoWordSection {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlDocument]$Document,

        [Parameter(Mandatory)]
        [hashtable]$Style,

        [Parameter()]
        [hashtable]$Label = @{}
    )

    $ns = Get-SpoWordNamespace -Document $Document
    foreach ($start in $Document.SelectNodes('//w:bookmarkStart', $ns)) {
        $name = $start.GetAttribute('name', $script:SpoWordNamespace)
        if (-not $name -or $name.StartsWith('_')) { continue }
        $id = $start.GetAttribute('id', $script:SpoWordNamespace)
        $end = $Document.SelectSingleNode("//w:bookmarkEnd[@w:id='$id']", $ns)
        if (-not $end) { continue }

        $index = 0
        $lines = @(foreach ($node in (Get-SpoWordSpan -Start $start -End $end)) {
                $index++
                Get-SpoWordLine -Node $node -Index $index -Style $Style -Label $Label
            })
        if ($lines.Count -eq 0) { continue }

        # Tells a changed section from the one a mapping was made for.
        $shape = @($lines | ForEach-Object { "$($_.Kind)|$($_.StyleId)|$($_.Text)" }) -join "`n"
        $hash = [System.Security.Cryptography.SHA256]::HashData([System.Text.Encoding]::UTF8.GetBytes($shape))

        [pscustomobject]@{
            Name        = $name
            Fingerprint = [System.Convert]::ToHexString($hash).Substring(0, 12).ToLowerInvariant()
            Line        = $lines
        }
    }
}

# One paragraph or table row, as a line of a section.
function Get-SpoWordLine {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node,

        [Parameter(Mandatory)]
        [int]$Index,

        [Parameter(Mandatory)]
        [hashtable]$Style,

        [Parameter()]
        [hashtable]$Label = @{}
    )

    $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument
    $isRow = $Node.LocalName -eq 'tr'
    $paragraph = if ($isRow) { $Node.SelectSingleNode('.//w:p', $ns) } else { $Node }

    $styleId = if ($paragraph) { Get-SpoWordStyle -Paragraph $paragraph } else { '' }
    $of = if ($styleId -and $Style.ContainsKey($styleId)) { $Style[$styleId] } else { $null }

    # The paragraph's own setting, or else its style's.
    $setting = {
        param([string]$XPath, [string]$FromStyle)
        $own = if ($paragraph) { $paragraph.SelectSingleNode($XPath, $ns) }
        if ($own) { return $own.GetAttribute('val', $script:SpoWordNamespace) }
        if ($of) { return $of.$FromStyle }
    }
    $outline = & $setting 'w:pPr/w:outlineLvl' 'Outline'
    $number = & $setting 'w:pPr/w:numPr/w:numId' 'Number'
    $indent = & $setting 'w:pPr/w:numPr/w:ilvl' 'Indent'

    # Outline level 9 is body text.
    $level = $null
    if ($null -ne $outline -and [int]$outline -lt 9) { $level = [int]$outline + 1 }
    $listLevel = $null
    if ($number -and $number -ne '0') { $listLevel = if ($indent) { [int]$indent + 1 } else { 1 } }

    $part = if ($isRow) {
        @($Node.SelectNodes('w:tc | w:sdt/w:sdtContent/w:tc', $ns) | ForEach-Object {
                @($_.SelectNodes('.//w:p', $ns) | ForEach-Object { Get-SpoWordText -Node $_ }) -join "`n"
            })
    }
    else { @((Get-SpoWordText -Node $Node) -split "`t") }

    [pscustomobject]@{
        Index     = $Index
        Kind      = $(if ($isRow) { 'Row' } else { 'Paragraph' })
        StyleId   = $styleId
        Style     = $(if ($of -and $of.Name) { $of.Name } else { $styleId })
        Level     = $level
        ListLevel = $listLevel
        Label     = $(if ($paragraph -and $Label.ContainsKey($paragraph)) { $Label[$paragraph] } else { '' })
        Text      = $part -join "`t"
        Part      = [string[]]$part
        Node      = $Node
    }
}
