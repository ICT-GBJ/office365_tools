<#
    Internal: the few things done to the XML of a Word document. Nothing here
    knows what a document is about, and nothing needs Word: a .docx or .dotx is
    a ZIP of XML.
#>

# The WordprocessingML namespace.
$script:SpoWordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function Get-SpoWordNamespace {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlNamespaceManager])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlDocument]$Document
    )

    $manager = [System.Xml.XmlNamespaceManager]::new($Document.NameTable)
    $manager.AddNamespace('w', $script:SpoWordNamespace)
    # The comma keeps PowerShell from unrolling the manager's prefixes.
    , $manager
}

function Add-SpoWordElement {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Parent,

        [Parameter(Mandatory)]
        [string]$Name
    )

    $element = $Parent.OwnerDocument.CreateElement('w', $Name, $script:SpoWordNamespace)
    $Parent.AppendChild($element)
}

# The order a run's properties have to be in, which Word insists on.
$script:SpoWordPropertyOrder = @(
    'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow',
    'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern',
    'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em',
    'lang', 'eastAsianLayout', 'specVanish', 'oMath')

# Adds a run property in its place among the others.
function Add-SpoWordProperty {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Properties,

        [Parameter(Mandatory)]
        [string]$Name
    )

    $element = $Properties.OwnerDocument.CreateElement('w', $Name, $script:SpoWordNamespace)
    $place = [array]::IndexOf($script:SpoWordPropertyOrder, $Name)
    foreach ($child in $Properties.ChildNodes) {
        if ([array]::IndexOf($script:SpoWordPropertyOrder, $child.LocalName) -gt $place) {
            return $Properties.InsertBefore($element, $child)
        }
    }

    return $Properties.AppendChild($element)
}

function Get-SpoWordStyle {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph
    )

    foreach ($child in $Paragraph.ChildNodes) {
        if ($child.LocalName -ne 'pPr') { continue }
        foreach ($property in $child.ChildNodes) {
            if ($property.LocalName -eq 'pStyle') { return $property.GetAttribute('val', $script:SpoWordNamespace) }
        }
    }

    return ''
}

# The runs of a paragraph or a content control, wherever they sit in it.
function Get-SpoWordRun {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node
    )

    $manager = Get-SpoWordNamespace -Document $Node.OwnerDocument
    @($Node.SelectNodes('.//w:r', $manager))
}

# The text of a paragraph: tabs as tabs, line breaks as new lines.
function Get-SpoWordText {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node
    )

    $text = [System.Text.StringBuilder]::new()
    foreach ($run in (Get-SpoWordRun -Node $Node)) {
        foreach ($child in $run.ChildNodes) {
            switch ($child.LocalName) {
                't' { [void]$text.Append($child.InnerText) }
                'tab' { [void]$text.Append("`t") }
                'br' { [void]$text.Append("`n") }
            }
        }
    }

    return $text.ToString()
}

# A copy of a paragraph without the bookmarks, which must stay unique.
function Copy-SpoWordParagraph {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph
    )

    $copy = $Paragraph.CloneNode($true)
    $manager = Get-SpoWordNamespace -Document $Paragraph.OwnerDocument
    foreach ($mark in @($copy.SelectNodes('.//w:bookmarkStart | .//w:bookmarkEnd', $manager))) {
        [void]$mark.ParentNode.RemoveChild($mark)
    }

    return $copy
}

# Marks a text element as keeping its leading and trailing spaces. The XML
# namespace has to carry its own prefix, which SetAttribute does not give it.
function Add-SpoWordSpace {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Element
    )

    $attribute = $Element.OwnerDocument.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace')
    $attribute.Value = 'preserve'
    $null = $Element.Attributes.SetNamedItem($attribute)
}

# Appends text to a run, a new line for every line break in it.
function Add-SpoWordText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Run,

        [Parameter()]
        [AllowEmptyString()]
        [string]$Text
    )

    $first = $true
    foreach ($line in ($Text -split "`r?`n")) {
        if (-not $first) { $null = Add-SpoWordElement -Parent $Run -Name 'br' }
        $first = $false

        $element = Add-SpoWordElement -Parent $Run -Name 't'
        Add-SpoWordSpace -Element $element
        $element.InnerText = $line
    }
}

# Replaces what a paragraph, or a content control's content, says. Each piece
# is a run with the formatting the first run had, and bold, italic or
# underlined on top.
function Edit-SpoWordContent {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Piece
    )

    $manager = Get-SpoWordNamespace -Document $Node.OwnerDocument
    $runs = @(Get-SpoWordRun -Node $Node)
    $format = $null
    foreach ($run in $runs) {
        $properties = $run.SelectSingleNode('w:rPr', $manager)
        if ($properties) { $format = $properties; break }
    }

    foreach ($child in @($Node.ChildNodes)) {
        if ($child.LocalName -in 'r', 'hyperlink', 'sdt', 'fldSimple', 'proofErr', 'ins', 'smartTag') {
            [void]$Node.RemoveChild($child)
        }
    }

    foreach ($item in $Piece) { Add-SpoWordPiece -Parent $Node -Piece $item -Format $format }
}

# Appends one piece to a paragraph, or to the element that holds runs: a run
# with the formatting given and bold, italic or underlined on top, or a link
# holding that run. A piece with an address becomes a link where the document can
# have one and is blue and underlined; elsewhere it stays text.
function Add-SpoWordPiece {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Parent,

        [Parameter(Mandatory)]
        $Piece,

        # The run properties the run starts from, or nothing.
        [Parameter()]
        [AllowNull()]
        $Format
    )

    $manager = Get-SpoWordNamespace -Document $Parent.OwnerDocument
    $address = [string]$Piece.PSObject.Properties['Link']?.Value
    $id = if ($address) { Get-SpoWordLinkId -Node $Parent -Url $address }

    $holder = $Parent
    if ($id) {
        $holder = Add-SpoWordElement -Parent $Parent -Name 'hyperlink'
        $relation = $Parent.OwnerDocument.CreateAttribute('r', 'id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $relation.Value = $id
        $null = $holder.Attributes.SetNamedItem($relation)
        [void]$holder.SetAttribute('history', $script:SpoWordNamespace, '1')
    }

    $run = Add-SpoWordElement -Parent $holder -Name 'r'
    if ($Format) { [void]$run.AppendChild($Format.CloneNode($true)) }

    $wanted = @()
    if ($Piece.PSObject.Properties['Bold']?.Value) { $wanted += 'b' }
    if ($Piece.PSObject.Properties['Italic']?.Value) { $wanted += 'i' }
    if ($Piece.PSObject.Properties['Underline']?.Value -or $id) { $wanted += 'u' }
    if ($id) { $wanted += 'color' }
    if ($wanted.Count -gt 0) {
        $properties = $run.SelectSingleNode('w:rPr', $manager)
        if (-not $properties) { $properties = Add-SpoWordElement -Parent $run -Name 'rPr' }
        foreach ($name in $wanted) {
            $element = $properties.SelectSingleNode("w:$name", $manager)
            # A link has the colour of a link, whatever the text around it has.
            if ($element -and -not ($id -and $name -eq 'color')) { continue }
            if (-not $element) { $element = Add-SpoWordProperty -Properties $properties -Name $name }
            if ($name -eq 'u') { [void]$element.SetAttribute('val', $script:SpoWordNamespace, 'single') }
            if ($name -eq 'color') { [void]$element.SetAttribute('val', $script:SpoWordNamespace, '0563C1') }
        }
    }

    Add-SpoWordText -Run $run -Text ([string]$Piece.Text)
}

# The document the links of the next write are made for, which has the
# relationships they need. Nothing outside it can hold a link: a header has
# relationships of its own.
$script:SpoWordLinkTarget = $null

# The id of the relationship that holds an address, made if there is none yet.
# Nothing where a link cannot be made, and the text stays text.
function Get-SpoWordLinkId {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node,

        [Parameter(Mandatory)]
        [string]$Url
    )

    $target = $script:SpoWordLinkTarget
    if (-not $target -or -not $target.Relationship -or $Node.OwnerDocument -ne $target.Part['word/document.xml']) { return }

    $address = $Url -replace ' ', '%20'
    if ($target.Link.ContainsKey($address)) { return $target.Link[$address] }

    $root = $target.Relationship.DocumentElement
    $taken = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($relation in $root.ChildNodes) {
        if ($relation -is [System.Xml.XmlElement]) { [void]$taken.Add($relation.GetAttribute('Id')) }
    }
    $number = 1
    while ($taken.Contains("rIdLink$number")) { $number++ }

    $element = $target.Relationship.CreateElement('Relationship', $root.NamespaceURI)
    [void]$element.SetAttribute('Id', "rIdLink$number")
    [void]$element.SetAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink')
    [void]$element.SetAttribute('Target', $address)
    [void]$element.SetAttribute('TargetMode', 'External')
    [void]$root.AppendChild($element)

    $target.Link[$address] = "rIdLink$number"
    return "rIdLink$number"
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
