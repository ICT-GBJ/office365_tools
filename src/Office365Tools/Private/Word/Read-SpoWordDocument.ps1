<#
    Internal: reading and saving a Word file. A .docx or .dotx is a ZIP of XML,
    so no Word is needed for either.
#>

# The parts of a file that hold text, what the styles and the numbering say about
# it, and nothing else.
function Read-SpoWordDocument {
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
    $relationship = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($full)
        try {
            # What the body points at, where a link needs a place.
            $entry = $zip.GetEntry('word/_rels/document.xml.rels')
            if ($entry) {
                $reader = [System.IO.StreamReader]::new($entry.Open(), [System.Text.Encoding]::UTF8)
                try {
                    $relationship = [System.Xml.XmlDocument]::new()
                    $relationship.XmlResolver = $null
                    $relationship.PreserveWhitespace = $true
                    $relationship.LoadXml($reader.ReadToEnd())
                }
                finally { $reader.Dispose() }
            }

            # The body first.
            $names = @($zip.Entries | ForEach-Object { $_.FullName } |
                    Where-Object { $_ -match '^word/(document|styles|numbering|header\d*|footer\d*|footnotes|endnotes)\.xml$' } |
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
    catch [System.IO.IOException] {
        # Word holds the file it has open.
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Document.Locked' $full), $_.Exception)
    }

    $document = $parts['word/document.xml']

    [pscustomobject]@{
        Path         = $full
        Part         = $parts
        # The relationships of the body, and the addresses links were made for.
        Relationship = $relationship
        Link         = [System.Collections.Generic.Dictionary[string, string]]::new()
        Namespace    = Get-SpoWordNamespace -Document $document
        Style        = $(if ($parts.Contains('word/styles.xml')) { Get-SpoWordStyleTable -Document $parts['word/styles.xml'] } else { @{} })
    }
}

# What each paragraph style says about a paragraph's place in the document, its
# own settings or else those of the style it is based on.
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

# Where a paragraph stands: its level as a heading (1 to 9), and its level in a
# numbered list, each from its own settings or else from its style.
function Get-SpoWordParagraphLevel {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph,

        [Parameter(Mandatory)]
        [hashtable]$Style
    )

    $ns = Get-SpoWordNamespace -Document $Paragraph.OwnerDocument
    $styleId = Get-SpoWordStyle -Paragraph $Paragraph
    $of = if ($styleId -and $Style.ContainsKey($styleId)) { $Style[$styleId] }

    $setting = {
        param([string]$XPath, [string]$FromStyle)
        $own = $Paragraph.SelectSingleNode($XPath, $ns)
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

    [pscustomobject]@{ Level = $level; ListLevel = $listLevel }
}

# Writes a copy of a Word file as a document, with the parts given in place of
# its own.
function Save-SpoWordDocument {
    [CmdletBinding()]
    param(
        # The file as Read-SpoWordDocument returns it.
        [Parameter(Mandatory)]
        $Document,

        [Parameter(Mandatory)]
        [string]$Path,

        # Names of the parts to write as they are in -Document now.
        [Parameter()]
        [string[]]$Part = @()
    )

    Copy-Item -LiteralPath $Document.Path -Destination $Path -Force
    (Get-Item -LiteralPath $Path).IsReadOnly = $false

    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $replace = {
            param([string]$Name, [string]$Content)
            $zip.GetEntry($Name).Delete()
            $writer = [System.IO.StreamWriter]::new($zip.CreateEntry($Name).Open(), [System.Text.UTF8Encoding]::new($false))
            try { $writer.Write($Content) }
            finally { $writer.Dispose() }
        }

        foreach ($name in $Part) { & $replace $name $Document.Part[$name].OuterXml }
        if ($Document.Link.Count -gt 0) { & $replace 'word/_rels/document.xml.rels' $Document.Relationship.OuterXml }

        # A template becomes a document.
        $reader = [System.IO.StreamReader]::new($zip.GetEntry('[Content_Types].xml').Open(), [System.Text.Encoding]::UTF8)
        try { $types = $reader.ReadToEnd() }
        finally { $reader.Dispose() }
        & $replace '[Content_Types].xml' ($types -replace 'wordprocessingml\.template\.main\+xml', 'wordprocessingml.document.main+xml')
    }
    finally { $zip.Dispose() }
}
