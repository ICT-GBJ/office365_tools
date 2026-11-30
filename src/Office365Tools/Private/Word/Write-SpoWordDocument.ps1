<#
.SYNOPSIS
    Internal: writes a list into a copy of a Word template, as a mapping says.
.DESCRIPTION
    Fills the fields, then the lines asked for, then the repeated blocks: once
    for every row of the list, or for every entry typed. The first and last line
    of a block mark where its output goes; the block's own lines are the
    patterns and are removed. A block with no row and no entry leaves nothing.
    Whatever the mapping does not name, and whatever has no value, keeps the
    template's text.

    No column of the list is dropped. A column named by -Column that the mapping
    neither places nor leaves out is written below its row, under its heading, in
    the block that takes the most columns; without a block for the rows, they are
    all written at the end of the document.

    The styles of the template do the layout and the numbering. Word is not
    needed: the result is a .docx written as XML.
.PARAMETER Template
    The template as Read-SpoWordTemplate returns it. Its XML is changed.
.PARAMETER Mapping
    The mapping, complete as ConvertTo-SpoTemplateMapping makes it.
.PARAMETER Row
    The rows of the list.
.PARAMETER RichText
    The columns holding HTML.
.PARAMETER Answer
    Question id to text, as Get-SpoWordQuestion names the questions.
.PARAMETER Entry
    For a typed block, by 'section|first line': one hashtable for each entry,
    from 'line.part' to text.
.PARAMETER Column
    The columns of the view, each of which is to be in the document unless the
    mapping leaves it out.
.PARAMETER Header
    Column name to heading.
.PARAMETER Path
    The .docx to write.
.OUTPUTS
    PSCustomObject with Path, Cell (every text written, for checking the PDF),
    Numbering (rows Word numbers otherwise than the list), Appended (headings of
    the columns written below the rows or at the end), AtEnd, and Replaced
    (columns whose value a person replaced in a field, shown nowhere else).
.EXAMPLE
    Write-SpoWordDocument -Template (Read-SpoWordTemplate $file) -Mapping $mapping -Row $rows -Path $docx
#>
function Write-SpoWordDocument {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Template,

        [Parameter(Mandatory)]
        $Mapping,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Row = @(),

        [Parameter()]
        [string[]]$RichText = @(),

        [Parameter()]
        [hashtable]$Answer = @{},

        [Parameter()]
        [hashtable]$Entry = @{},

        [Parameter()]
        [string[]]$Column = @(),

        [Parameter()]
        [hashtable]$Header = @{},

        [Parameter(Mandatory)]
        [string]$Path
    )

    $cells = [System.Collections.Generic.List[object]]::new()
    # Every line that ends up on a page, to be looked for in the PDF.
    $note = {
        param([int]$Position, [string]$Column, [string]$Text)
        foreach ($line in ($Text -split "[`r`n`t]+")) {
            if ($line.Trim()) { $cells.Add([pscustomobject]@{ Row = $Position; Column = $Column; Text = $line.Trim() }) }
        }
    }

    # -- The fields ------------------------------------------------------------
    $values = Get-SpoWordFieldValue -Mapping $Mapping -Row $Row -RichText $RichText -Answer $Answer
    foreach ($field in $Template.Field) {
        if (-not $values.ContainsKey($field.Name)) { continue }
        foreach ($control in $field.Node) { Edit-SpoWordControl -Control $control -Text $values[$field.Name] }
        & $note 0 $field.Name $values[$field.Name]
    }

    $headings = [System.Collections.Generic.List[object]]::new()

    # What the mapping gives no place is written below the rows, so nothing the
    # list holds is lost.
    $place = Get-SpoWordPlacement -Template $Template -Mapping $Mapping -Column $Column -Answer $Answer -Row $Row -RichText $RichText
    $appended = [System.Collections.Generic.List[string]]::new()
    $named = $Header
    # The values of a row in the columns without a place, as labelled paragraphs.
    $rest = {
        param($Record, [int]$Position, $Pattern)

        foreach ($name in $place.Unplaced) {
            $property = $Record.PSObject.Properties[$name]
            if (-not $property) { continue }
            $html = $name -in $RichText
            $text = ConvertTo-SpoCellText -Value $property.Value -DateFormat $Mapping.DateFormat -Html:$html
            if (-not "$text".Trim()) { continue }

            $heading = if ($named[$name]) { $named[$name] } else { $name }
            if (-not $appended.Contains($heading)) { $appended.Add($heading) }
            $paragraphs = @(if ($html) { ConvertTo-SpoWordText -Value $property.Value -Html })
            $label = [pscustomobject]@{ Text = "$($heading): "; Bold = $true }

            if ($paragraphs.Count -eq 0) {
                New-SpoWordRestParagraph -Pattern $Pattern -Document $Template.Part['word/document.xml'] -Piece $label, ([pscustomobject]@{ Text = $text })
            }
            else {
                for ($at = 0; $at -lt $paragraphs.Count; $at++) {
                    $pieces = @(if ($at -eq 0) { $label }) + @($paragraphs[$at].Piece)
                    New-SpoWordRestParagraph -Pattern $Pattern -Document $Template.Part['word/document.xml'] -Piece $pieces
                }
            }
            & $note $Position $name $text
        }
    }

    foreach ($section in $Mapping.Section) {
        $there = @($Template.Section | Where-Object { $_.Name -eq $section.Name })[0]

        # -- Lines asked for ---------------------------------------------------
        foreach ($index in $section.Ask) {
            $line = $there.Line[$index - 1]
            for ($part = 1; $part -le $line.Part.Count; $part++) {
                $text = "$($Answer["Line|$($section.Name)|$index|$part"])"
                if (-not $text) { continue }
                Edit-SpoWordLinePart -Node $line.Node -Count $line.Part.Count -Part $part -Text $text
                & $note 0 $section.Name $text
            }
        }

        # -- Repeated blocks ---------------------------------------------------
        foreach ($block in $section.Block) {
            $pattern = @($there.Line[($block.First - 1)..($block.Last - 1)])
            $mapped = @{}
            foreach ($line in $block.Line) { $mapped[$line.Index] = $line }

            $written = [System.Collections.Generic.List[object]]::new()
            $anchor = $pattern[0].Node

            # One line of the block for one row or entry; $value gives the text
            # of a part.
            $write = {
                param($Line, [int]$Position, [scriptblock]$Value, [string]$Wanted)

                $spec = $mapped[$Line.Index]
                $nodes = [System.Collections.Generic.List[object]]::new()

                if (-not $spec) {
                    # A spacer is repeated with the block; any other line nobody
                    # mapped is a pattern only.
                    if (-not $Line.Text.Trim()) { $nodes.Add((Copy-SpoWordLine -Node $Line.Node)) }
                }
                elseif ($spec.AsIs) {
                    $nodes.Add((Copy-SpoWordLine -Node $Line.Node))
                }
                else {
                    $filled = @($spec.Part | Where-Object { $_.Source -eq $Wanted } | ForEach-Object {
                            [pscustomobject]@{ Part = $_; Value = (& $Value $_) }
                        })
                    # A line whose columns are all empty for this row says
                    # nothing and is left out.
                    $empty = $Wanted -eq 'Column' -and $filled.Count -gt 0 -and
                    @($filled | Where-Object { $null -ne $_.Value -and "$($_.Value.Text)".Trim() }).Count -eq 0

                    if (-not $empty) {
                        $rich = if ($Line.Part.Count -eq 1 -and $Line.Kind -eq 'Paragraph' -and $filled.Count -eq 1 -and $filled[0].Value.Paragraph) {
                            @($filled[0].Value.Paragraph)
                        }
                        if ($rich -and $null -eq $Line.ListLevel) {
                            # A paragraph of the pattern for each paragraph.
                            foreach ($paragraph in $rich) {
                                $node = Copy-SpoWordLine -Node $Line.Node
                                Edit-SpoWordContent -Node $node -Piece $paragraph.Piece
                                $nodes.Add($node)
                            }
                        }
                        else {
                            $node = Copy-SpoWordLine -Node $Line.Node
                            if ($rich) {
                                # One paragraph, so its list mark stands once.
                                $pieces = @(for ($i = 0; $i -lt $rich.Count; $i++) {
                                        if ($i -gt 0) { [pscustomobject]@{ Text = "`n" } }
                                        $rich[$i].Piece
                                    })
                                Edit-SpoWordContent -Node $node -Piece $pieces
                            }
                            else {
                                foreach ($part in $spec.Part) {
                                    if ($part.Index -gt $Line.Part.Count -or $part.Source -eq 'Keep') { continue }
                                    $found = @($filled | Where-Object { $_.Part.Index -eq $part.Index })
                                    $text = if ($found.Count -gt 0) { "$($found[0].Value.Text)" } else { '' }
                                    Edit-SpoWordLinePart -Node $node -Count $Line.Part.Count -Part $part.Index -Text $text `
                                        -Paragraph $(if ($found.Count -gt 0) { $found[0].Value.Paragraph })
                                }
                            }
                            $nodes.Add($node)
                        }

                        foreach ($item in $filled) { & $note $Position "$($section.Name) $($Line.Index)" "$($item.Value.Text)" }
                    }
                }

                foreach ($node in $nodes) {
                    [void]$anchor.ParentNode.InsertBefore($node, $anchor)
                    $written.Add($node)
                }
                $nodes
            }

            if ($block.Source -eq 'Typed') {
                foreach ($typed in @($Entry["$($section.Name)|$($block.First)"] | Where-Object { $_ })) {
                    foreach ($line in $pattern) {
                        $null = & $write $line 0 {
                            param($Part)
                            [pscustomobject]@{ Text = "$($typed["$($line.Index).$($Part.Index)"])"; Paragraph = $null }
                        } 'Ask'
                    }
                }
            }
            else {
                $segments = @(Get-SpoBlockSegment -Line $pattern -Level $(if ($block.LevelBy) { $block.Level } else { @() }))
                if (-not $block.LevelBy) { $segments = @([pscustomobject]@{ Number = 1; Start = $block.First; Index = @($pattern.Index) }) }
                $deepest = $segments[-1].Number

                foreach ($planned in @(Get-SpoBlockRow -Row $Row -Block $block -Deepest $deepest)) {
                    $segment = @($segments | Where-Object { $_.Number -eq $planned.Level })[0]
                    if (-not $segment) { $segment = $segments[-1] }
                    $title = if ($null -eq $planned.Row) {
                        "$($Answer["Parent|$($section.Name)|$($block.First)|$($planned.Number)"])"
                    }

                    foreach ($index in (Get-SpoLevelLine -Segment $segments -Number $segment.Number -Mapped $mapped)) {
                        $line = $there.Line[$index - 1]

                        $nodes = @(& $write $line $planned.Position {
                                param($Part)
                                if ($null -eq $planned.Row) {
                                    # A stand-in has a title and nothing else: the
                                    # first column of its level's first line.
                                    $first = @(Get-SpoLineColumn -Mapped $mapped -Index $segment.Start)
                                    if ($first.Count -gt 0 -and $Part.Column -eq $first[0]) {
                                        $text = if ($title) { $title } else { [string][char]0x2026 }
                                        return [pscustomobject]@{ Text = $text; Paragraph = $null }
                                    }
                                    return [pscustomobject]@{ Text = ''; Paragraph = $null }
                                }

                                $property = $planned.Row.PSObject.Properties[$Part.Column]
                                $value = if ($property) { $property.Value }
                                $html = $Part.Column -in $RichText
                                $paragraphs = if ($html) { @(ConvertTo-SpoWordText -Value $value -Html) }
                                [pscustomobject]@{
                                    Text      = ConvertTo-SpoCellText -Value $value -DateFormat $Mapping.DateFormat -Html:$html
                                    Paragraph = $paragraphs
                                }
                            } 'Column')

                        if ($block.LevelBy -and $index -eq $segment.Start -and $nodes.Count -gt 0 -and $planned.Number) {
                            $headings.Add([pscustomobject]@{ Node = $nodes[0]; Number = $planned.Number; Block = "$($section.Name)|$($block.First)"; Segments = $segments; Line = $there.Line })
                        }
                    }

                    if ($null -eq $planned.Row -or "$($section.Name)|$($block.First)" -ne $place.Block) { continue }
                    if ($pattern[0].Kind -eq 'Row') {
                        # A row of a table takes the rest in its last cell.
                        $into = @($written | Select-Object -Last 1)[0]
                        $cell = @($into.SelectNodes('w:tc | w:sdt/w:sdtContent/w:tc', $Template.Namespace))[-1]
                        foreach ($node in (& $rest $planned.Row $planned.Position $cell.SelectSingleNode('w:p', $Template.Namespace))) {
                            [void]$cell.AppendChild($node)
                        }
                    }
                    else {
                        # A paragraph like the block's plain text. Never a heading
                        # or a numbered line, which would be counted as one.
                        $plain = $pattern | Where-Object { $null -eq $_.Level -and $null -eq $_.ListLevel } | Select-Object -First 1
                        foreach ($node in (& $rest $planned.Row $planned.Position $(if ($plain) { $plain.Node }))) {
                            [void]$anchor.ParentNode.InsertBefore($node, $anchor)
                            $written.Add($node)
                        }
                    }
                }
            }

            foreach ($line in $pattern) {
                Remove-SpoWordLine -Node $line.Node -First $(if ($written.Count) { $written[0] }) -Last $(if ($written.Count) { $written[$written.Count - 1] })
            }
        }
    }

    # -- Rows without a block: at the end ----------------------------------------
    if (-not $place.Block -and $place.Unplaced.Count -gt 0) {
        $document = $Template.Part['word/document.xml']
        $body = $document.SelectSingleNode('/w:document/w:body', $Template.Namespace)
        $last = $body.SelectSingleNode('w:sectPr', $Template.Namespace)
        $position = 0
        foreach ($record in $Row) {
            $position++
            $nodes = @(& $rest $record $position $null)
            if ($nodes.Count -eq 0) { continue }
            foreach ($node in @(New-SpoWordRestParagraph -Document $document) + $nodes) {
                if ($last) { [void]$body.InsertBefore($node, $last) }
                else { [void]$body.AppendChild($node) }
            }
        }
    }

    $numbering = @(Get-SpoWordNumberingDifference -Template $Template -Heading $headings.ToArray())

    # -- Save, as a document rather than a template -----------------------------
    $full = [System.IO.Path]::GetFullPath($Path)
    Copy-Item -LiteralPath $Template.Path -Destination $full -Force
    (Get-Item -LiteralPath $full).IsReadOnly = $false

    $zip = [System.IO.Compression.ZipFile]::Open($full, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $replace = {
            param([string]$Name, [string]$Content)
            $zip.GetEntry($Name).Delete()
            $writer = [System.IO.StreamWriter]::new($zip.CreateEntry($Name).Open(), [System.Text.UTF8Encoding]::new($false))
            try { $writer.Write($Content) }
            finally { $writer.Dispose() }
        }

        foreach ($name in @($Template.Part.Keys | Where-Object { $_ -notin 'word/styles.xml', 'word/numbering.xml' })) {
            & $replace $name $Template.Part[$name].OuterXml
        }

        $reader = [System.IO.StreamReader]::new($zip.GetEntry('[Content_Types].xml').Open(), [System.Text.Encoding]::UTF8)
        try { $types = $reader.ReadToEnd() }
        finally { $reader.Dispose() }
        & $replace '[Content_Types].xml' ($types -replace 'wordprocessingml\.template\.main\+xml', 'wordprocessingml.document.main+xml')
    }
    finally { $zip.Dispose() }

    [pscustomobject]@{
        Path      = $full
        Cell      = $cells.ToArray()
        Numbering = $numbering
        Appended  = $appended.ToArray()
        AtEnd     = -not $place.Block
        Replaced  = $place.Replaced
    }
}

# A copy of a paragraph or row to write into: no bookmarks, and no identifiers
# that have to be unique.
function Copy-SpoWordLine {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node
    )

    $copy = Copy-SpoWordParagraph -Paragraph $Node
    $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument
    foreach ($id in @($copy.SelectNodes('.//w:sdtPr/w:id', $ns))) { [void]$id.ParentNode.RemoveChild($id) }
    foreach ($element in @($copy) + @($copy.SelectNodes('.//*'))) {
        foreach ($attribute in @($element.Attributes | Where-Object { $_.LocalName -in 'paraId', 'textId' })) {
            [void]$element.Attributes.Remove($attribute)
        }
    }

    return $copy
}

# A paragraph for a value that has no place: like the pattern when there is one,
# and a plain one otherwise. Without pieces it is empty.
function New-SpoWordRestParagraph {
    [CmdletBinding(SupportsShouldProcess)]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlDocument]$Document,

        [Parameter()]
        [AllowNull()]
        $Pattern,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Piece = @()
    )

    if (-not $PSCmdlet.ShouldProcess('paragraph')) { return }

    $node = if ($Pattern) { Copy-SpoWordLine -Node $Pattern } else { $Document.CreateElement('w', 'p', $script:SpoWordNamespace) }
    Edit-SpoWordContent -Node $node -Piece $Piece
    return $node
}

# Takes a pattern line out. Bookmarks it holds move to what was written in its
# place, or stay where it was.
function Remove-SpoWordLine {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node,

        [Parameter()]
        $First,

        [Parameter()]
        $Last
    )

    if (-not $PSCmdlet.ShouldProcess($Node.LocalName)) { return }

    $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument
    $parent = $Node.ParentNode
    foreach ($mark in @($Node.SelectNodes('.//w:bookmarkStart | .//w:bookmarkEnd', $ns))) {
        $start = $mark.LocalName -eq 'bookmarkStart'
        $into = if ($start) { $First } else { $Last }
        if ($into -and $into.LocalName -ne 'p') {
            $paragraphs = @($into.SelectNodes('.//w:p', $ns))
            $into = if ($paragraphs.Count) { if ($start) { $paragraphs[0] } else { $paragraphs[-1] } }
        }

        if (-not $into) { [void]$parent.InsertBefore($mark, $Node) }
        elseif ($start) {
            $properties = $into.SelectSingleNode('w:pPr', $ns)
            if ($properties) { [void]$into.InsertAfter($mark, $properties) }
            else { [void]$into.PrependChild($mark) }
        }
        else { [void]$into.AppendChild($mark) }
    }
    [void]$parent.RemoveChild($Node)

    # A table cell has to keep a paragraph.
    if ($parent.LocalName -eq 'tc' -and -not $parent.SelectSingleNode('w:p', $ns)) {
        $null = Add-SpoWordElement -Parent $parent -Name 'p'
    }
}

# Writes the text of one part of a line: what follows the (Part - 1)th tab of a
# paragraph, or a cell of a row. -Paragraph gives the paragraphs of rich text,
# which a cell keeps as paragraphs.
function Edit-SpoWordLinePart {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node,

        [Parameter(Mandatory)]
        [int]$Count,

        [Parameter(Mandatory)]
        [int]$Part,

        [Parameter()]
        [AllowEmptyString()]
        [string]$Text,

        [Parameter()]
        [AllowNull()]
        [object[]]$Paragraph
    )

    $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument

    if ($Node.LocalName -ne 'tr') {
        if ($Count -eq 1 -and -not (Get-SpoWordText -Node $Node)) {
            Edit-SpoWordContent -Node $Node -Piece @([pscustomobject]@{ Text = $Text })
        }
        else {
            Edit-SpoWordLine -Paragraph $Node -Segment @{ ($Part - 1) = $Text }
        }
        return
    }

    $cell = @($Node.SelectNodes('w:tc | w:sdt/w:sdtContent/w:tc', $ns))[$Part - 1]
    $paragraphs = @($cell.SelectNodes('.//w:p', $ns))
    $first = $paragraphs[0]
    foreach ($extra in ($paragraphs | Select-Object -Skip 1)) { [void]$extra.ParentNode.RemoveChild($extra) }

    $rich = @($Paragraph | Where-Object { $_ })
    if ($rich.Count -eq 0) {
        Edit-SpoWordContent -Node $first -Piece @([pscustomobject]@{ Text = $Text })
        return
    }

    $after = $first
    for ($i = 0; $i -lt $rich.Count; $i++) {
        $target = $first
        if ($i -gt 0) {
            $target = Copy-SpoWordLine -Node $first
            [void]$after.ParentNode.InsertAfter($target, $after)
            $after = $target
        }
        Edit-SpoWordContent -Node $target -Piece $rich[$i].Piece
    }
}

# Writes the value of a content control.
function Edit-SpoWordControl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Control,

        [Parameter(Mandatory)]
        [string]$Text
    )

    $ns = Get-SpoWordNamespace -Document $Control.OwnerDocument
    $properties = $Control.SelectSingleNode('w:sdtPr', $ns)
    # Neither a placeholder any more, nor tied to data Word would put back.
    foreach ($child in @($properties.ChildNodes | Where-Object { $_.LocalName -in 'showingPlcHdr', 'dataBinding' })) {
        [void]$properties.RemoveChild($child)
    }

    $content = $Control.SelectSingleNode('w:sdtContent', $ns)
    $target = $content
    $paragraphs = @($content.SelectNodes('.//w:p', $ns))
    if ($paragraphs.Count -gt 0) {
        $target = $paragraphs[0]
        foreach ($extra in ($paragraphs | Select-Object -Skip 1)) { [void]$extra.ParentNode.RemoveChild($extra) }
    }
    Edit-SpoWordContent -Node $target -Piece @([pscustomobject]@{ Text = $Text })

    foreach ($style in @($target.SelectNodes('.//w:rStyle[@w:val="PlaceholderText"]', $ns))) {
        [void]$style.ParentNode.RemoveChild($style)
    }
}

# The rows whose heading Word numbers otherwise than the list does. Counted
# are the numbered headings of the styles each level's first line has.
function Get-SpoWordNumberingDifference {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Template,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Heading = @()
    )

    $document = $Template.Part['word/document.xml']
    foreach ($group in ($Heading | Group-Object -Property Block)) {
        $one = $group.Group[0]
        $level = @{}
        foreach ($segment in $one.Segments) {
            $line = $one.Line[$segment.Start - 1]
            # Only a numbered heading is numbered by Word.
            if ($null -eq $line.Level -or $null -eq $line.ListLevel) { continue }
            $level[$line.StyleId] = $segment.Number
        }
        if ($level.Count -eq 0) { continue }

        $written = @{}
        foreach ($item in $group.Group) { $written[$item.Node] = $item.Number }

        $count = @{}
        foreach ($paragraph in $document.SelectNodes('//w:body//w:p', $Template.Namespace)) {
            $style = Get-SpoWordStyle -Paragraph $paragraph
            if (-not $level.ContainsKey($style)) { continue }
            $depth = $level[$style]
            $count[$depth] = 1 + $count[$depth]
            foreach ($deeper in @($count.Keys | Where-Object { $_ -gt $depth })) { $count.Remove($deeper) }

            if (-not $written.ContainsKey($paragraph)) { continue }
            $number = @(1..$depth | ForEach-Object { [int]$count[$_] }) -join '.'
            if ($written[$paragraph] -ne $number) {
                [pscustomobject]@{ List = $written[$paragraph]; Document = $number }
            }
        }
    }
}
