#
# A made-up Word template for the tests: one of everything the tools can fill,
# in a document small enough to read here that Word still opens. It is built
# rather than stored, so that no real template, with its names and addresses, is
# ever part of the repository.
#

function New-TestWordTemplate {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseShouldProcessForStateChangingFunctions', '',
        Justification = 'Writes a test file into a temporary folder.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSReviewUnusedParameter', '',
        Justification = 'The parameters are read in the script blocks below.')]
    param(
        [Parameter(Mandatory)]
        [string]$Path,

        # Bookmarks or content controls to leave out, by name.
        [string[]]$Omit = @(),

        # What the last line of the section 'Body' says.
        [string]$Closing = 'none'
    )

    $encode = { param([string]$Text) [System.Security.SecurityElement]::Escape($Text) }

    # One run; a tab, a line break or a symbol written as {tab}, {br} or {sym}.
    $run = {
        param([string]$Text)
        $inner = foreach ($piece in [regex]::Split($Text, '(\{tab\}|\{br\}|\{sym\})')) {
            if ($piece -eq '{tab}') { '<w:tab/>' }
            elseif ($piece -eq '{br}') { '<w:br/>' }
            elseif ($piece -eq '{sym}') { '<w:sym w:font="Wingdings" w:char="F0E0"/>' }
            elseif ($piece) { "<w:t xml:space=""preserve"">$(& $encode $piece)</w:t>" }
        }
        "<w:r>$($inner -join '')</w:r>"
    }
    $marks = @{ Overview = 1; Body = 2; Rows = 3; Annex = 4; _Hidden = 5 }
    $start = { param([string]$Name) if ($Name -and $Name -notin $Omit) { "<w:bookmarkStart w:id=""$($marks[$Name])"" w:name=""$Name""/>" } }
    $end = { param([string]$Name) if ($Name -and $Name -notin $Omit) { "<w:bookmarkEnd w:id=""$($marks[$Name])""/>" } }
    $paragraph = {
        param([string]$Style, [string]$Text, [string]$From, [string]$To)
        "<w:p><w:pPr><w:pStyle w:val=""$Style""/></w:pPr>$(& $start $From)$(& $run $Text)$(& $end $To)</w:p>"
    }
    $control = {
        param([string]$Title, [string]$Content, [string]$Properties = '<w:text/>')
        if ($Title -in $Omit) { return $Content }
        "<w:sdt><w:sdtPr><w:alias w:val=""$Title""/><w:tag w:val=""$Title""/><w:id w:val=""$([math]::Abs($Title.GetHashCode()) % 100000)""/>$Properties</w:sdtPr><w:sdtContent>$Content</w:sdtContent></w:sdt>"
    }
    $cell = { param([string]$Content) "<w:tc><w:tcPr><w:tcW w:w=""3000"" w:type=""dxa""/></w:tcPr>$Content</w:tc>" }

    $body = @(
        & $control 'Readers' "$(& $paragraph 'Normal' '- Name')$(& $paragraph 'Normal' '- Name')" '<w:richText/>'
        "<w:p>$(& $control 'Day' (& $run 'dd.mm.yyyy') '<w:date><w:dateFormat w:val="dd.MM.yyyy"/></w:date>')</w:p>"
        "<w:p>$(& $run 'In ')$(& $control 'Place' '<w:r><w:rPr><w:b/></w:rPr><w:t>Town</w:t></w:r>')</w:p>"
        "<w:p>$(& $control 'Room' '<w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t>Click to enter</w:t></w:r>' '<w:showingPlcHdr/><w:dataBinding w:xpath="/a" w:storeItemID="{00000000-0000-0000-0000-000000000000}"/><w:text/>')</w:p>"
        # Neither a table of contents nor a control around another is a field.
        '<w:sdt><w:sdtPr><w:alias w:val="Contents"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Contents</w:t></w:r></w:p></w:sdtContent></w:sdt>'
        "<w:sdt><w:sdtPr><w:alias w:val=""Around""/></w:sdtPr><w:sdtContent><w:p>$(& $control 'Inner' (& $run 'inner'))</w:p></w:sdtContent></w:sdt>"

        & $paragraph 'List1' 'Opening' 'Overview'
        & $paragraph 'List1' 'ITEM'
        & $paragraph 'List2' 'SUBITEM'
        & $paragraph 'List1' 'Closing' '' 'Overview'

        & $paragraph 'Head1' 'Opening' 'Body'
        & $paragraph 'Note' 'Welcome text'
        & $paragraph 'Reference' 'ref{tab}OWNER'
        & $paragraph 'Head1' 'Done earlier'
        & $paragraph 'Reference' '+{tab}done{tab}00/00{tab}TASK'
        & $paragraph 'Head1' 'ITEM'
        & $paragraph 'Note' '...'
        & $paragraph 'Marked' '...'
        & $paragraph 'Reference' '00/00{tab}OWNER'
        & $paragraph 'Head2' 'SUBITEM'
        & $paragraph 'Note' '...'
        & $paragraph 'Reference' '00/00{tab}OWNER'
        & $paragraph 'Head1' 'Closing'
        & $paragraph 'Note' $Closing
        # As Word writes it when whole paragraphs were selected: the bookmark
        # ends at the start of the next one.
        "<w:p>$(& $end 'Body')$(& $run 'After the body')</w:p>"

        '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
        "<w:tr>$(& $cell (& $paragraph 'Normal' 'No'))$(& $cell (& $paragraph 'Normal' 'Subject'))$(& $cell (& $paragraph 'Normal' 'Owner'))</w:tr>"
        "<w:tr>$(& $cell (& $paragraph 'Normal' '0' 'Rows'))$(& $cell (& $paragraph 'Normal' 'SUBJECT'))$(& $cell (& $paragraph 'Normal' 'OWNER' '' 'Rows'))</w:tr>"
        '</w:tbl>'

        & $paragraph 'Reference' '00/00{tab}TASK{tab}{sym} OWNER' 'Annex' 'Annex'
        & $paragraph 'Normal' 'Hidden' '_Hidden' '_Hidden'
        '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1134" w:left="1418" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
    ) -join ''

    $style = {
        param([string]$Id, [string]$Name, [string]$Paragraph, [string]$BasedOn)
        $based = if ($BasedOn) { "<w:basedOn w:val=""$BasedOn""/>" }
        "<w:style w:type=""paragraph"" w:styleId=""$Id""><w:name w:val=""$Name""/>$based<w:pPr>$Paragraph</w:pPr></w:style>"
    }
    $styles = @(
        & $style 'Normal' 'Normal' ''
        & $style 'Head1' 'heading 1' '<w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/>' 'Normal'
        & $style 'Head2' 'heading 2' '<w:numPr><w:ilvl w:val="1"/></w:numPr><w:outlineLvl w:val="1"/>' 'Head1'
        & $style 'Note' 'Note' '' 'Normal'
        & $style 'Marked' 'Marked' '<w:numPr><w:numId w:val="2"/></w:numPr>' 'Normal'
        & $style 'Reference' 'Reference' '' 'Normal'
        & $style 'List1' 'List level 1' '<w:numPr><w:numId w:val="3"/></w:numPr>' 'Normal'
        & $style 'List2' 'List level 2' '<w:numPr><w:ilvl w:val="1"/></w:numPr>' 'List1'
    ) -join ''

    $level = {
        param([int]$At, [string]$Format, [string]$Text)
        "<w:lvl w:ilvl=""$At""><w:start w:val=""1""/><w:numFmt w:val=""$Format""/><w:lvlText w:val=""$Text""/></w:lvl>"
    }
    $numbering = @(
        "<w:abstractNum w:abstractNumId=""1"">$(& $level 0 'decimal' '%1.')$(& $level 1 'decimal' '%1.%2')</w:abstractNum>"
        "<w:abstractNum w:abstractNumId=""2"">$(& $level 0 'bullet' '>')</w:abstractNum>"
        "<w:abstractNum w:abstractNumId=""3"">$(& $level 0 'decimal' '%1.')$(& $level 1 'decimal' '%1.%2')</w:abstractNum>"
        '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num><w:num w:numId="3"><w:abstractNumId w:val="3"/></w:num>'
    ) -join ''

    $main = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    $relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $kind = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $parts = [ordered]@{
        '[Content_Types].xml'          = "$head<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/><Override PartName=""/word/document.xml"" ContentType=""$kind.template.main+xml""/><Override PartName=""/word/styles.xml"" ContentType=""$kind.styles+xml""/><Override PartName=""/word/numbering.xml"" ContentType=""$kind.numbering+xml""/><Override PartName=""/word/header1.xml"" ContentType=""$kind.header+xml""/></Types>"
        '_rels/.rels'                  = "$head<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""$relation/officeDocument"" Target=""word/document.xml""/></Relationships>"
        'word/_rels/document.xml.rels' = "$head<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""$relation/styles"" Target=""styles.xml""/><Relationship Id=""rId2"" Type=""$relation/numbering"" Target=""numbering.xml""/><Relationship Id=""rId3"" Type=""$relation/header"" Target=""header1.xml""/></Relationships>"
        'word/document.xml'            = "$head<w:document xmlns:w=""$main"" xmlns:r=""$relation""><w:body>$body</w:body></w:document>"
        'word/styles.xml'              = "$head<w:styles xmlns:w=""$main"">$styles</w:styles>"
        'word/numbering.xml'           = "$head<w:numbering xmlns:w=""$main"">$numbering</w:numbering>"
        'word/header1.xml'             = "$head<w:hdr xmlns:w=""$main""><w:p>$(& $run 'Letter from ')$(& $control 'Place' (& $run 'Town'))</w:p></w:hdr>"
    }

    Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($name in $parts.Keys) {
            $writer = [System.IO.StreamWriter]::new($zip.CreateEntry($name).Open(), [System.Text.UTF8Encoding]::new($false))
            try { $writer.Write($parts[$name]) }
            finally { $writer.Dispose() }
        }
    }
    finally { $zip.Dispose() }

    return $Path
}

# The XML of one part of a document.
function Get-TestWordPart {
    param(
        [Parameter(Mandatory)]
        [string]$Path,

        [string]$Name = 'word/document.xml'
    )

    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $reader = [System.IO.StreamReader]::new($zip.GetEntry($Name).Open(), [System.Text.Encoding]::UTF8)
        try { return $reader.ReadToEnd() }
        finally { $reader.Dispose() }
    }
    finally { $zip.Dispose() }
}

# What a written document holds, paragraph by paragraph: "style|text", a tab
# shown as > and a line break as /.
function Get-TestWordParagraph {
    param(
        [Parameter(Mandatory)]
        [string]$Path,

        [string]$Name = 'word/document.xml'
    )

    [xml]$document = Get-TestWordPart -Path $Path -Name $Name
    $ns = [System.Xml.XmlNamespaceManager]::new($document.NameTable)
    $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
    foreach ($paragraph in $document.SelectNodes('//w:p', $ns)) {
        $style = $paragraph.SelectSingleNode('w:pPr/w:pStyle/@w:val', $ns)
        $text = foreach ($node in $paragraph.SelectNodes('.//w:r/w:t | .//w:r/w:tab | .//w:r/w:br', $ns)) {
            if ($node.LocalName -eq 't') { $node.InnerText } elseif ($node.LocalName -eq 'tab') { '>' } else { '/' }
        }
        "$(if ($style) { $style.Value })|$($text -join '')"
    }
}
