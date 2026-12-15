<#
.SYNOPSIS
    Internal: writes a list into a copy of a Word document, where its
    placeholders say.
.DESCRIPTION
    Every block is written once for each row, in place of the lines between its
    markers. With "level from", the headings of the block are its levels: a row
    gets the heading of its level and what follows it, so headings that stand
    one after another share the lines below them. An item that has sub-items but
    no row of its own gets its heading, with the title given for it.

    A line whose placeholders are all empty for a row is left out, as is a table
    row; a numbered heading of a level stays, because Word counts it. Whatever
    stands outside a block takes each value of the list once.

    A text that {{#empty}} names stands for no value in every column: it is not
    written, no line is kept for it, and it is not looked for in the PDF.

    "only where" makes a block take only the rows that have a value in the
    columns named. A condition may ask for the text of the value instead, "is" or
    "is not". Rows that follow each other with the same number have the
    heading of their item once. Lines between #if and #else are written for a row
    that has a value in the column, those between #else and /if for one that has
    none; "#if rows" around a block writes what stands there only if the block
    has rows. A row that no block takes is left out and is not looked for in the
    PDF.

    No column of the view is dropped. A column the template names nowhere is
    written below each item under its heading, unless the template leaves it out
    with "without". Nothing else in the document is touched.

    The styles of the template do the layout and the numbering. Word is not
    needed: the result is a .docx written as XML.
.PARAMETER Document
    The file as Read-SpoWordDocument returns it. Its XML is changed.
.PARAMETER Plan
    Its placeholders, as Get-SpoWordPlan returns them.
.PARAMETER Resolved
    The columns they mean, as Resolve-SpoWordPlan returns them.
.PARAMETER Row
    The rows of the list.
.PARAMETER Column
    The columns of the view.
.PARAMETER Header
    Column name to heading.
.PARAMETER RichText
    The columns holding HTML.
.PARAMETER DateFormat
    How a date is written where the placeholder names no format.
.PARAMETER ParentTitle
    Number to title, for items that have only sub-items.
.PARAMETER Path
    The .docx to write.
.OUTPUTS
    PSCustomObject with Path, Cell (every text written, for checking the PDF),
    Appended (headings of the columns written below the items), Numbering (rows
    Word numbers otherwise than the list), Missing (values that were written
    nowhere, which is a fault, each with its Row, Column, Value, Label of the row
    and Id of the item) and Link (the addresses written as links in the
    text of the document, which the PDF has to hold as links).
.EXAMPLE
    Write-SpoWordList -Document $document -Plan $plan -Resolved $resolved -Row $rows -Column Title -Path $docx
#>
function Write-SpoWordList {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Document,

        [Parameter(Mandatory)]
        $Plan,

        [Parameter(Mandatory)]
        $Resolved,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Row = @(),

        [Parameter()]
        [string[]]$Column = @(),

        [Parameter()]
        [hashtable]$Header = @{},

        [Parameter()]
        [string[]]$RichText = @(),

        [Parameter()]
        [string]$DateFormat = 'yyyy-MM-dd',

        [Parameter()]
        [hashtable]$ParentTitle = @{},

        [Parameter(Mandatory)]
        [string]$Path
    )

    $body = $Document.Part['word/document.xml']
    $script:SpoWordLinkTarget = $Document
    Initialize-SpoWordEmptyMark -Mark $Plan.Empty
    $cells = [System.Collections.Generic.List[object]]::new()
    $written = [System.Collections.Generic.HashSet[string]]::new()
    $appended = [System.Collections.Generic.List[string]]::new()
    $headings = [System.Collections.Generic.List[object]]::new()
    # Copies the script blocks below read.
    $names = $Header
    $titles = $ParentTitle
    $heading = { param([string]$Name) if ($names[$Name]) { $names[$Name] } else { $Name } }
    $format = Get-SpoWordColumnFormat -Plan $Plan -Resolved $Resolved

    # Every line that ends up on a page, to be looked for in the PDF.
    $note = {
        param([int]$Position, [string]$Name, [string]$Text)
        foreach ($said in (Get-SpoWordSaidLine -Text $Text)) {
            $cells.Add([pscustomobject]@{ Row = $Position; Column = & $heading $Name; Text = $said })
        }
    }

    # -- What each block holds, and what no placeholder shows ---------------------
    $blocks = @(Get-SpoWordBlockShape -Document $Document -Plan $Plan -Resolved $Resolved)
    $placement = Get-SpoWordPlacement -Plan $Plan -Resolved $Resolved -Block $blocks -Column $Column
    $inValue = Get-SpoWordParagraphColumn -Plan $Plan -Resolved $Resolved
    # How many rows each block writes, and which rows any block writes at all: a
    # row that every block leaves out, as the template says, is not looked for.
    $rowsOf = @{}
    $taken = [System.Collections.Generic.HashSet[int]]::new()

    # The instructions go: what then says nothing was only a marker.
    foreach ($paragraph in $Plan.Directive) { Remove-SpoWordDirective -Paragraph $paragraph }

    # -- The blocks ----------------------------------------------------------------
    foreach ($block in $blocks) {
        $anchor = $block.Range[0]
        $inRows = $anchor.ParentNode.LocalName -eq 'tbl'
        $layout = @(Get-SpoWordLayout -Unit $block.Unit -Head $block.Head)
        # A paragraph like the block's plain text, never a heading or a numbered
        # line, which would be counted as one.
        $plain = @($block.Unit | Where-Object {
                $_.LocalName -eq 'p' -and @($block.Head | ForEach-Object { $_.Node }) -notcontains $_ -and
                $null -eq (Get-SpoWordParagraphLevel -Paragraph $_ -Style $Document.Style).ListLevel
            } | Sort-Object { -not $inValue.ContainsKey($_) } -Stable) | Select-Object -First 1

        $order = @(Get-SpoWordRowOrder -Row $Row -LevelBy $block.LevelBy -SortBy $block.SortBy -Deepest $block.Deepest `
                -Where $block.Where -RichText $RichText -DateFormat $DateFormat)
        $rowsOf[$block.Number] = @($order | Where-Object { $null -ne $_.Row }).Count
        foreach ($each in $order) { if ($null -ne $each.Row) { $null = $taken.Add($each.Position) } }

        $beforeNumber = ''
        $before = $null
        foreach ($planned in $order) {
            $standIn = $null -eq $planned.Row

            # An item that goes on in the next row has its heading once.
            $previous = $before
            $repeat = (-not $standIn) -and $planned.Number -and $null -ne $previous -and $planned.Number -eq $beforeNumber
            $beforeNumber = $planned.Number
            $before = $planned.Row

            $shown = @(foreach ($item in $layout) {
                    if (-not $item.Group) { if (-not $standIn) { $item.Node } }
                    elseif ($item.Group -notcontains $planned.Level) { continue }
                    elseif ($item.Depth) { if ($item.Depth -eq $planned.Level -and -not $repeat) { $item.Node } }
                    elseif (-not $standIn) { $item.Node }
                })

            # Lines for a row that has a value in a column, or that has none.
            if (-not $standIn -and $block.Condition.Count -gt 0) {
                $shown = @($shown | Where-Object {
                        $holds = $true
                        foreach ($need in $block.Condition[$_]) {
                            $said = (Get-SpoWordValue -Record $planned.Row -Column $need.Column -DateFormat $DateFormat -RichText $RichText).Text
                            if ((Test-SpoWordCondition -Text $said -Operator $need.Operator -Expected $need.Expected) -ne $need.Holds) { $holds = $false }
                        }
                        $holds
                    })
            }

            # What the headings of the item showed is not shown again: it counts as
            # written if it is the same, and else is written below the item.
            $differs = @()
            $same = @()
            if ($repeat) {
                $columns = @($layout | Where-Object { $_.Depth -eq $planned.Level } | ForEach-Object { Get-SpoWordInnerParagraph -Node $_.Node } |
                        Where-Object { $inValue.ContainsKey($_) } | ForEach-Object { $inValue[$_] } | Select-Object -Unique)
                foreach ($name in $columns) {
                    $now = (Get-SpoWordValue -Record $planned.Row -Column $name -DateFormat $DateFormat -RichText $RichText).Text
                    if (-not $now) { continue }
                    if ($now -eq (Get-SpoWordValue -Record $previous -Column $name -DateFormat $DateFormat -RichText $RichText).Text) {
                        $null = $written.Add("$($planned.Position)|$name")
                        $same += $name
                    }
                    else { $differs += $name }
                }
            }
            if ($shown.Count -eq 0) { continue }

            # A stand-in has a title and nothing else: the first column its
            # heading shows, apart from the numbers.
            $titled = ''
            if ($standIn) {
                $titled = @($shown | Where-Object { $inValue.ContainsKey($_) } | ForEach-Object { $inValue[$_] } |
                        Where-Object { $_ -ne $block.LevelBy }) | Select-Object -First 1
            }

            $value = {
                param([string]$Body)
                $of = $Resolved.Value[$Body]
                if ($standIn) {
                    $text = ''
                    if ($of.Column -eq $block.LevelBy) { $text = $planned.Number }
                    elseif ($of.Column -eq $titled) {
                        $text = "$($titles[$planned.Number])"
                        if (-not $text) { $text = [string][char]0x2026 }
                        & $note 0 $of.Column $text
                    }
                    return [pscustomobject]@{ Text = $text; Paragraph = @() }
                }

                $found = Get-SpoWordValue -Record $planned.Row -Column $of.Column -Format $of.Format -DateFormat $DateFormat -RichText $RichText
                if ($found.Text) {
                    $null = $written.Add("$($planned.Position)|$($of.Column)")
                    & $note $planned.Position $of.Column $found.Text
                }
                return $found
            }

            # The copies are filled aside, then moved into place.
            $top = $anchor.OwnerDocument.CreateElement('w', 'sdtContent', $script:SpoWordNamespace)
            $keep = [System.Collections.Generic.HashSet[object]]::new()
            $number = $null
            foreach ($node in $shown) {
                $copy = Copy-SpoWordUnit -Node $node
                [void]$top.AppendChild($copy)
                $own = @($block.Head | Where-Object { $_.Node -eq $node }) | Select-Object -First 1
                if (-not $own -or -not $own.Numbered) { continue }
                $null = $keep.Add($copy)
                if (-not $number -and $planned.Number -and $own.Depth -eq $planned.Level) { $number = $copy }
            }
            $null = Complete-SpoWordNode -Node $top -Top $top -Value $value -Style $Document.Style -Keep $keep

            if ($number) {
                $headings.Add([pscustomobject]@{ Node = $number; Number = $planned.Number; Position = $planned.Position; Column = $block.LevelBy })
            }

            $last = $null
            while ($top.FirstChild) {
                $last = $top.FirstChild
                [void]$anchor.ParentNode.InsertBefore($last, $anchor)
            }

            # -- What the template gives no place ----------------------------------
            if ($standIn) { continue }
            $here = @($shown | ForEach-Object { Get-SpoWordInnerParagraph -Node $_ } |
                    Where-Object { $inValue.ContainsKey($_) } | ForEach-Object { $inValue[$_] }) + $same
            $wanted = @(@(if ($block.Number -eq $placement.Primary) { $placement.Unplaced; $differs }) +
                @($placement.Only[$block.Number] | Where-Object { $_ -and $_ -notin $here }) | Select-Object -Unique)

            $more = @(foreach ($name in $wanted) {
                    $found = Get-SpoWordValue -Record $planned.Row -Column $name -DateFormat $DateFormat -RichText $RichText
                    if (-not $found.Text) { continue }
                    $title = & $heading $name
                    if (-not $appended.Contains($title)) { $appended.Add($title) }
                    $null = $written.Add("$($planned.Position)|$name")
                    & $note $planned.Position $name $found.Text
                    [pscustomobject]@{ Heading = $title; Value = $found }
                })
            if ($more.Count -eq 0) { continue }

            if ($inRows) {
                # A table takes them in the last cell of the item's last row.
                if (-not $last) { continue }
                $cell = @($last.SelectNodes('descendant-or-self::w:tr[1]/w:tc | descendant-or-self::w:tr[1]/w:sdt/w:sdtContent/w:tc', $Document.Namespace))[-1]
                $like = $cell.SelectSingleNode('w:p', $Document.Namespace)
                foreach ($item in $more) {
                    foreach ($node in (New-SpoWordAppendedParagraph -Document $body -Pattern $like -Heading $item.Heading -Value $item.Value)) {
                        [void]$cell.AppendChild($node)
                    }
                }
            }
            else {
                foreach ($item in $more) {
                    foreach ($node in (New-SpoWordAppendedParagraph -Document $body -Pattern $plain -Heading $item.Heading -Value $item.Value)) {
                        [void]$anchor.ParentNode.InsertBefore($node, $anchor)
                    }
                }
            }
        }

        Remove-SpoWordRange -Element $block.Range
    }

    # -- What stands around blocks only where they have rows ------------------------
    foreach ($condition in @($Plan.Condition | Where-Object { $_.Rows })) {
        $has = @($condition.Surrounds | Where-Object { $rowsOf[$_] -gt 0 }).Count -gt 0
        $part = 0
        $doomed = [System.Collections.Generic.List[object]]::new()
        foreach ($node in @($condition.IfLine.ParentNode.ChildNodes)) {
            if ($node -eq $condition.IfLine) { $part = 1; continue }
            if ($condition.ElseLine -and $node -eq $condition.ElseLine) { $part = 2; continue }
            if ($node -eq $condition.EndLine) { break }
            $drop = if ($part -eq 1) { -not $has } elseif ($part -eq 2) { $has } else { $false }
            if ($drop -and $node -is [System.Xml.XmlElement]) { $doomed.Add($node) }
        }
        foreach ($node in $doomed) { Remove-SpoWordNode -Node $node -Top $null }
    }

    # -- Outside the blocks: each value of the list once --------------------------
    $value = {
        param([string]$Body)
        $of = $Resolved.Value[$Body]
        $texts = [System.Collections.Generic.List[string]]::new()
        $paragraphs = [System.Collections.Generic.List[object]]::new()
        $pieces = [System.Collections.Generic.List[object]]::new()
        $linked = $false
        $position = 0
        foreach ($record in $Row) {
            $position++
            $found = Get-SpoWordValue -Record $record -Column $of.Column -Format $of.Format -DateFormat $DateFormat -RichText $RichText
            if (-not $found.Text) { continue }
            $null = $written.Add("$position|$($of.Column)")
            if ($texts.Contains($found.Text)) { continue }
            $texts.Add($found.Text)
            foreach ($paragraph in $found.Paragraph) { $paragraphs.Add($paragraph) }
            if ($pieces.Count -gt 0) { $pieces.Add([pscustomobject]@{ Text = ', '; Bold = $false; Italic = $false; Underline = $false; Link = '' }) }
            if ($found.HasLink) { $linked = $true; foreach ($piece in $found.Piece) { $pieces.Add($piece) } }
            else { $pieces.Add([pscustomobject]@{ Text = $found.Text; Bold = $false; Italic = $false; Underline = $false; Link = '' }) }
            & $note 0 $of.Column $found.Text
        }
        return [pscustomobject]@{
            Text = $texts -join ', '; Paragraph = $paragraphs.ToArray(); Piece = $(if ($linked) { $pieces.ToArray() } else { @() }); HasLink = $linked
        }
    }

    # Not Select-Object -Unique, which takes one XML element for any other.
    $outside = [System.Collections.Generic.HashSet[object]]::new()
    foreach ($item in $Plan.Value) { if ($item.Block -eq 0) { $null = $outside.Add($item.Paragraph) } }
    foreach ($paragraph in $outside) {
        $parent = $paragraph.ParentNode
        $done = Complete-SpoWordNode -Node $paragraph -Top $null -Value $value -Style $Document.Style
        if ($parent -and $done.Count -gt 0 -and $done.Filled -eq 0) { Remove-SpoWordNode -Node $paragraph }
    }
    foreach ($paragraph in $Plan.Directive) {
        if ($paragraph.ParentNode -and -not $inValue.ContainsKey($paragraph) -and (Test-SpoWordBlank -Node $paragraph)) {
            Remove-SpoWordNode -Node $paragraph
        }
    }

    # -- How Word numbers the headings ------------------------------------------
    $numbering = @()
    if ($headings.Count -gt 0) {
        $labels = Get-SpoWordListLabel -Document $body -Numbering $Document.Part['word/numbering.xml'] -Style $Document.Style
        $numbering = @(foreach ($item in $headings) {
                $null = $written.Add("$($item.Position)|$($item.Column)")
                $said = [regex]::Match("$($labels[$item.Node])", '\d+(\.\d+)*').Value
                if ($said -and $said -ne $item.Number) { [pscustomobject]@{ List = $item.Number; Document = $said } }
            })
    }

    $missing = @(
        $position = 0
        foreach ($record in $Row) {
            $position++
            if (-not $taken.Contains($position)) { continue }
            foreach ($name in @($Column | Where-Object { $_ -notin $Resolved.Without })) {
                if ($written.Contains("$position|$name")) { continue }
                $lost = (Get-SpoWordValue -Record $record -Column $name -DateFormat $DateFormat -RichText $RichText).Text
                if (-not $lost) { continue }

                # What the row is, to be found in the list: its title, or else the
                # first of its other columns that says something.
                $label = ''
                foreach ($other in @('Title') + @($Column)) {
                    if ($other -eq $name) { continue }
                    $said = (Get-SpoWordValue -Record $record -Column $other -DateFormat $DateFormat -RichText $RichText).Text
                    if ($said) { $label = $said; break }
                }
                $short = { param([string]$Text, [int]$Length) $one = ($Text -replace '\s+', ' ').Trim(); if ($one.Length -gt $Length) { $one.Substring(0, $Length - 3) + '...' } else { $one } }

                [pscustomobject]@{
                    Row    = $position
                    Column = & $heading $name
                    Value  = & $short $lost 80
                    Label  = & $short $label 50
                    Id     = $record.PSObject.Properties['ID']?.Value
                }
            }
        })

    $full = [System.IO.Path]::GetFullPath($Path)
    Save-SpoWordDocument -Document $Document -Path $full -Part @($Document.Part.Keys | Where-Object { $_ -notin 'word/styles.xml', 'word/numbering.xml' })
    $script:SpoWordLinkTarget = $null

    # What the list holds, written as the document has it, and what else was
    # written: all of it has to be in the PDF.
    $expected = @(Get-SpoWordExpectedCell -Row $Row -Column @($Column | Where-Object { $_ -notin $Resolved.Without }) `
            -RichText $RichText -Format $format -DateFormat $DateFormat -Only @($taken) |
            ForEach-Object { [pscustomobject]@{ Row = $_.Row; Column = & $heading $_.Column; Text = $_.Text } })
    $known = [System.Collections.Generic.HashSet[string]]::new([string[]]@($expected | ForEach-Object { "$($_.Row)|$($_.Column)|$($_.Text)" }))
    Initialize-SpoWordEmptyMark -Mark @()

    [pscustomobject]@{
        Path      = $full
        Cell      = $expected + @($cells | Where-Object { $known.Add("$($_.Row)|$($_.Column)|$($_.Text)") })
        Appended  = $appended.ToArray()
        Numbering = $numbering
        Missing   = $missing
        # The links the document holds, which the PDF has to have too.
        Link      = @($Document.Link.Keys | ForEach-Object { [pscustomobject]@{ Href = $_ } })
    }
}

# The texts the document says stand for no value, as they are compared.
$script:SpoWordEmptyMark = @()

function Initialize-SpoWordEmptyMark {
    [CmdletBinding()]
    param(
        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$Mark = @()
    )

    $script:SpoWordEmptyMark = @($Mark | Where-Object { $_ } | ForEach-Object { ConvertTo-SpoPlaceholderName -Text $_ })
}

# Whether a text is one the document says stands for no value: the same text,
# whatever its case, spaces and dashes.
function Test-SpoWordEmptyMark {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Text
    )

    if ($script:SpoWordEmptyMark.Count -eq 0 -or -not $Text.Trim()) { return $false }
    return $script:SpoWordEmptyMark -contains (ConvertTo-SpoPlaceholderName -Text $Text)
}

# The value of one column of a row, as text and, for rich text, as paragraphs.
function Get-SpoWordValue {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Record,

        [Parameter(Mandatory)]
        [string]$Column,

        [Parameter()]
        [string]$Format,

        [Parameter()]
        [string]$DateFormat = 'yyyy-MM-dd',

        [Parameter()]
        [string[]]$RichText = @()
    )

    $property = $Record.PSObject.Properties[$Column]
    $value = if ($property) { $property.Value }
    $rich = $Column -in $RichText

    $text = if ($Format -and $value -is [System.IFormattable]) { $value.ToString($Format, [cultureinfo]::CurrentCulture) }
    else { ConvertTo-SpoCellText -Value $value -DateFormat $DateFormat -Html:$rich }

    # What the document says stands for no value is none.
    if (Test-SpoWordEmptyMark -Text "$text") {
        return [pscustomobject]@{ Text = ''; Paragraph = @(); Piece = @(); HasLink = $false }
    }

    # Rich text has paragraphs, and a Hyperlink column the one a link makes.
    $paragraph = @(
        if ($rich) { ConvertTo-SpoWordText -Value $value -Html -SiteUrl $script:O365State.SiteUrl }
        elseif (Get-SpoWordLinkValue -Value $value) { ConvertTo-SpoWordText -Value $value }
    )
    $linked = @($paragraph | ForEach-Object { $_.Piece } | Where-Object { $_.Link }).Count -gt 0

    [pscustomobject]@{
        Text      = "$text".Trim()
        Paragraph = $paragraph
        # Inside a line, a value that has links is written as these pieces.
        Piece     = @(if ($linked) { ConvertTo-SpoWordInlinePiece -Paragraph $paragraph })
        HasLink   = $linked
    }
}

# Whether a value meets a condition: it has a value, or it is, or is not, the
# text asked for. Case, spaces and the kind of dash do not count.
function Test-SpoWordCondition {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Text,

        # Is or IsNot, or nothing to ask only whether there is a value.
        [Parameter()]
        [string]$Operator = '',

        [Parameter()]
        [string]$Expected = ''
    )

    if (-not $Operator) { return [bool]$Text }

    $same = (ConvertTo-SpoPlaceholderName -Text $Text) -eq (ConvertTo-SpoPlaceholderName -Text $Expected)
    return $(if ($Operator -eq 'IsNot') { -not $same } else { $same })
}

# The format each column is first written in.
function Get-SpoWordColumnFormat {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        $Plan,

        [Parameter(Mandatory)]
        $Resolved
    )

    $format = @{}
    foreach ($value in $Plan.Value) {
        $of = $Resolved.Value[$value.Body]
        if (-not $format.ContainsKey($of.Column)) { $format[$of.Column] = $of.Format }
    }

    return $format
}

# Every value the document has to hold: each line of each column of each row, as
# a reader sees it, however it is laid out there.
function Get-SpoWordExpectedCell {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Row,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [string[]]$Column,

        [Parameter()]
        [string[]]$RichText = @(),

        [Parameter()]
        [hashtable]$Format = @{},

        [Parameter()]
        [string]$DateFormat = 'yyyy-MM-dd',

        # The positions of the rows that count, or all of them.
        [Parameter()]
        [int[]]$Only
    )

    $position = 0
    foreach ($record in $Row) {
        $position++
        if ($PSBoundParameters.ContainsKey('Only') -and $position -notin $Only) { continue }
        foreach ($name in $Column) {
            $found = Get-SpoWordValue -Record $record -Column $name -Format $Format[$name] -DateFormat $DateFormat -RichText $RichText
            foreach ($said in (Get-SpoWordSaidLine -Text $found.Text)) {
                [pscustomobject]@{ Row = $position; Column = $name; Text = $said }
            }
        }
    }
}

# The lines of a text as they are looked for in a PDF.
function Get-SpoWordSaidLine {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Text
    )

    foreach ($line in ($Text -split "[`r`n`t]+")) {
        # A bullet or a list number may be drawn by the document itself.
        $said = ($line -replace "^\s*(\u2022|\d+\.)\s+").Trim()
        if ($said) { $said }
    }
}

# The columns of a selection a placeholder can name: those of the view, and any
# other the list has.
function Get-SpoWordColumn {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Selection
    )

    foreach ($name in $Selection.Column) {
        [pscustomobject]@{ Name = $name; Heading = $(if ($Selection.Header[$name]) { $Selection.Header[$name] } else { $name }); InView = $true }
    }
    # Not what SharePoint keeps for its own views.
    foreach ($name in @($Selection.Header.Keys | Sort-Object)) {
        if ($name -in $Selection.Column -or $name -match '^(_|LinkTitle|LinkFilename|Edit$|DocIcon$)') { continue }
        [pscustomobject]@{ Name = $name; Heading = [string]$Selection.Header[$name]; InView = $false }
    }
}

# Every column a document names, in a placeholder or an instruction that reads
# its value.
function Get-SpoWordNamedColumn {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        $Resolved
    )

    @(
        $Resolved.Value.Values | ForEach-Object { $_.Column }
        $Resolved.LevelBy.Values
        $Resolved.SortBy.Values | ForEach-Object { $_ }
        $Resolved.Where.Values | ForEach-Object { $_ }
        $Resolved.Condition.Values | ForEach-Object { $_.Column }
    ) | Where-Object { $_ } | Select-Object -Unique
}

# Paragraph to the columns its placeholders show.
function Get-SpoWordParagraphColumn {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        $Plan,

        [Parameter(Mandatory)]
        $Resolved
    )

    $shown = @{}
    foreach ($value in $Plan.Value) {
        if (-not $shown.ContainsKey($value.Paragraph)) { $shown[$value.Paragraph] = [System.Collections.Generic.List[string]]::new() }
        $shown[$value.Paragraph].Add($Resolved.Value[$value.Body].Column)
    }

    return $shown
}

# What each block is made of: the lines repeated, the headings that are its
# levels, and the columns it shows. Reads the document and changes nothing.
function Get-SpoWordBlockShape {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Document,

        [Parameter(Mandatory)]
        $Plan,

        [Parameter(Mandatory)]
        $Resolved
    )

    $labels = Get-SpoWordListLabel -Document $Document.Part['word/document.xml'] -Numbering $Document.Part['word/numbering.xml'] -Style $Document.Style
    $shown = Get-SpoWordParagraphColumn -Plan $Plan -Resolved $Resolved
    $marker = [System.Collections.Generic.HashSet[object]]::new()
    foreach ($paragraph in $Plan.Directive) { $null = $marker.Add($paragraph) }

    foreach ($block in $Plan.Block) {
        $range = @(Get-SpoWordRangeElement -Range $block.Range)
        # A line that holds a marker and nothing else is not repeated.
        $unit = @($range | Where-Object {
                $holds = @(Get-SpoWordInnerParagraph -Node $_ | Where-Object { $marker.Contains($_) }).Count -gt 0
                -not ($holds -and (Test-SpoWordBlank -Node $_))
            })
        $levelBy = "$($Resolved.LevelBy[$block.Number])"
        $head = @(if ($levelBy) { Get-SpoWordHead -Unit $unit -Style $Document.Style -Label $labels -Value $shown -LevelBy $levelBy })

        # Node to what a row has to hold for it to be written: the column of each
        # condition it stands in, and whether it stands before #else or after.
        $needs = @{}
        foreach ($condition in @($Plan.Condition | Where-Object { $_.Block -eq $block.Number })) {
            $at = @{}
            $siblings = @($condition.IfLine.ParentNode.ChildNodes)
            for ($i = 0; $i -lt $siblings.Count; $i++) { $at[$siblings[$i]] = $i }
            $from = $at[$condition.IfLine]
            $to = $at[$condition.EndLine]
            $middle = if ($condition.ElseLine) { $at[$condition.ElseLine] } else { $to }
            foreach ($node in $unit) {
                if (-not $at.ContainsKey($node)) { continue }
                $place = $at[$node]
                $holds = if ($place -gt $from -and $place -lt $middle) { $true } elseif ($place -gt $middle -and $place -lt $to) { $false } else { $null }
                if ($null -eq $holds) { continue }
                if (-not $needs.ContainsKey($node)) { $needs[$node] = [System.Collections.Generic.List[object]]::new() }
                $asks = $Resolved.Condition[$condition.Number]
                $needs[$node].Add([pscustomobject]@{ Column = $asks.Column; Operator = $asks.Operator; Expected = $asks.Expected; Holds = $holds })
            }
        }

        [pscustomobject]@{
            Number    = $block.Number
            Range     = $range
            Unit      = $unit
            LevelBy   = $levelBy
            SortBy    = @($Resolved.SortBy[$block.Number] | Where-Object { $_ })
            Where     = @($Resolved.Where[$block.Number] | Where-Object { $_ })
            Condition = $needs
            Head      = $head
            Deepest   = $(if ($head.Count -gt 0) { @($head | ForEach-Object { $_.Depth } | Sort-Object -Unique).Count } else { 1 })
            # Word shows the numbers where every heading is numbered.
            Shows     = [bool]($head.Count -gt 0 -and @($head | Where-Object { -not $_.Numbered }).Count -eq 0)
            Column    = @($Plan.Value | Where-Object { $_.Block -eq $block.Number } | ForEach-Object { $Resolved.Value[$_.Body].Column })
        }
    }
}

# Which columns no placeholder shows, the block that takes them, and for each
# block the columns that only it shows.
function Get-SpoWordPlacement {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Plan,

        [Parameter(Mandatory)]
        $Resolved,

        # Number, LevelBy, Shows and Column of every block.
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Block,

        [Parameter()]
        [string[]]$Column = @()
    )

    $named = @($Plan.Value | ForEach-Object { $Resolved.Value[$_.Body].Column })
    $numbers = @($Block | Where-Object { $_.Shows } | ForEach-Object { $_.LevelBy })
    # The block that shows the most takes the rest.
    $primary = @($Block | Sort-Object { @($_.Column).Count } -Descending -Stable) | Select-Object -First 1

    $only = @{}
    foreach ($one in $Block) {
        $elsewhere = @($Plan.Value | Where-Object { $_.Block -ne $one.Number } | ForEach-Object { $Resolved.Value[$_.Body].Column })
        $only[$one.Number] = @($one.Column | Select-Object -Unique | Where-Object {
                $_ -notin $elsewhere -and $_ -notin $Resolved.Without -and -not ($one.Shows -and $_ -eq $one.LevelBy)
            })
    }

    [pscustomobject]@{
        Unplaced = @($Column | Where-Object { $_ -notin $named -and $_ -notin $numbers -and $_ -notin $Resolved.Without })
        Primary  = $(if ($primary) { $primary.Number } else { 0 })
        Only     = $only
    }
}

# The headings of a block that show a value, each with its depth: those in
# heading styles, or else those of a numbered list with several levels.
function Get-SpoWordHead {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Unit,

        [Parameter(Mandatory)]
        [hashtable]$Style,

        [Parameter(Mandatory)]
        [hashtable]$Label,

        # Paragraph to the columns it shows.
        [Parameter(Mandatory)]
        [hashtable]$Value,

        # The column with the numbers, which a template that has no heading styles
        # shows in its headings.
        [Parameter()]
        [string]$LevelBy = ''
    )

    $candidates = @(foreach ($node in $Unit) {
            if ($node.LocalName -ne 'p' -or -not $Value.ContainsKey($node)) { continue }
            $level = Get-SpoWordParagraphLevel -Paragraph $node -Style $Style
            [pscustomobject]@{
                Node      = $node
                Level     = $level.Level
                ListLevel = $level.ListLevel
                Numbered  = "$($Label[$node])" -match '[\p{L}\p{Nd}]'
            }
        })

    $by = 'Level'
    $found = @($candidates | Where-Object { $null -ne $_.Level })
    if ($found.Count -eq 0) {
        $by = 'ListLevel'
        $found = @($candidates | Where-Object { $null -ne $_.ListLevel -and $_.Numbered })
        if (@($found | ForEach-Object { $_.ListLevel } | Sort-Object -Unique).Count -lt 2) {
            # No style says which line is a heading: the lines one after another
            # that show the numbers are, the first for level 1, the next for level 2.
            $run = [System.Collections.Generic.List[object]]::new()
            if ($LevelBy) {
                foreach ($candidate in $candidates) {
                    if (@($Value[$candidate.Node]) -contains $LevelBy) { $run.Add($candidate); continue }
                    if ($run.Count -gt 0) { break }
                }
            }
            if ($run.Count -lt 2) { return }
            for ($i = 0; $i -lt $run.Count; $i++) {
                [pscustomobject]@{ Node = $run[$i].Node; Depth = $i + 1; Numbered = $run[$i].Numbered }
            }
            return
        }
    }

    $levels = @($found | ForEach-Object { $_.$by } | Sort-Object -Unique)
    foreach ($head in $found) {
        [pscustomobject]@{ Node = $head.Node; Depth = [array]::IndexOf($levels, $head.$by) + 1; Numbered = $head.Numbered }
    }
}

# Every unit of a block with the depths it is written for. Headings one after
# another share what follows them; what stands before the first heading is
# written for every row.
function Get-SpoWordLayout {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Unit,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$Head = @()
    )

    $layout = [System.Collections.Generic.List[object]]::new()
    $group = $null
    $afterHead = $false
    foreach ($node in $Unit) {
        $own = @($Head | Where-Object { $_.Node -eq $node }) | Select-Object -First 1
        if ($own) {
            if (-not $afterHead) { $group = [System.Collections.Generic.List[int]]::new() }
            $group.Add($own.Depth)
            $afterHead = $true
        }
        elseif (-not (Test-SpoWordBlank -Node $node)) { $afterHead = $false }

        $layout.Add([pscustomobject]@{ Node = $node; Depth = $(if ($own) { $own.Depth } else { 0 }); Group = $group })
    }

    $layout
}

# Whether an element says and shows nothing, instructions apart.
function Test-SpoWordBlank {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node
    )

    $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument
    if ($Node.SelectSingleNode('.//w:drawing | .//w:pict | .//w:object | .//w:sym | .//w:fldChar | .//w:fldSimple', $ns)) { return $false }

    foreach ($paragraph in (Get-SpoWordInnerParagraph -Node $Node)) {
        $text = @(Get-SpoWordSegment -Paragraph $paragraph | ForEach-Object { $_.Value }) -join ''
        $found = @(Find-SpoWordPlaceholder -Text $text | Where-Object { $_.Kind -ne 'Value' })
        for ($i = $found.Count - 1; $i -ge 0; $i--) { $text = $text.Remove($found[$i].Start, $found[$i].Length) }
        if ($text.Trim()) { return $false }
    }

    return $true
}

# Takes the instructions out of a paragraph, leaving what else it says.
function Remove-SpoWordDirective {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph
    )

    if (-not $PSCmdlet.ShouldProcess('instruction')) { return }

    $segments = @(Get-SpoWordSegment -Paragraph $Paragraph)
    $found = @(Find-SpoWordPlaceholder -Text (@($segments | ForEach-Object { $_.Value }) -join '') | Where-Object { $_.Kind -ne 'Value' })
    for ($i = $found.Count - 1; $i -ge 0; $i--) {
        Edit-SpoWordSpan -Segment $segments -Start $found[$i].Start -Length $found[$i].Length -Text ''
    }
}

# Replaces a stretch of a paragraph's text, however many pieces Word keeps it in.
# The new text looks like the first of them.
function Edit-SpoWordSpan {
    [CmdletBinding()]
    param(
        # The paragraph's pieces, as Get-SpoWordSegment returns them.
        [Parameter(Mandatory)]
        [object[]]$Segment,

        [Parameter(Mandatory)]
        [int]$Start,

        [Parameter(Mandatory)]
        [int]$Length,

        [Parameter()]
        [AllowEmptyString()]
        [string]$Text
    )

    $end = $Start + $Length
    $first = @($Segment | Where-Object { $_.Value.Length -gt 0 -and $_.Start -le $Start -and $Start -lt $_.Start + $_.Value.Length }) | Select-Object -First 1
    $last = @($Segment | Where-Object { $_.Value.Length -gt 0 -and $_.Start -lt $end -and $end -le $_.Start + $_.Value.Length }) | Select-Object -First 1

    $prefix = $first.Value.Substring(0, $Start - $first.Start)
    $suffix = $last.Value.Substring($end - $last.Start)

    foreach ($between in @($Segment | Where-Object { $_.Start -gt $first.Start -and $_.Start -lt $last.Start })) {
        if ($between.Element.ParentNode) { [void]$between.Element.ParentNode.RemoveChild($between.Element) }
    }
    if ($last -ne $first) {
        if ($suffix) {
            $last.Element.InnerText = $suffix
            Add-SpoWordSpace -Element $last.Element
        }
        else { [void]$last.Element.ParentNode.RemoveChild($last.Element) }
        $suffix = ''
    }

    $lines = @($Text.Replace("`t", ' ') -split "`r?`n")
    $element = $first.Element
    $element.InnerText = $prefix + $lines[0]
    Add-SpoWordSpace -Element $element
    $first.Value = $element.InnerText
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $break = $element.OwnerDocument.CreateElement('w', 'br', $script:SpoWordNamespace)
        [void]$element.ParentNode.InsertAfter($break, $element)
        $next = $element.OwnerDocument.CreateElement('w', 't', $script:SpoWordNamespace)
        Add-SpoWordSpace -Element $next
        $next.InnerText = $lines[$i]
        [void]$element.ParentNode.InsertAfter($next, $break)
        $element = $next
    }
    if ($suffix) {
        $element.InnerText += $suffix
        # What the paragraph says there now, for the placeholder before this one.
        if ($element -eq $first.Element) { $first.Value = $element.InnerText }
    }
}

# Replaces a stretch of a paragraph's text with pieces, which may be links: the
# run that holds the stretch is cut in two, and what is written goes between.
function Edit-SpoWordSpanPiece {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph,

        # The paragraph's pieces, as Get-SpoWordSegment returns them.
        [Parameter(Mandatory)]
        [object[]]$Segment,

        [Parameter(Mandatory)]
        [int]$Start,

        [Parameter(Mandatory)]
        [int]$Length,

        [Parameter(Mandatory)]
        [object[]]$Piece
    )

    # The text leaves its place to a mark, which is then found again.
    $mark = "$([char]0xE000)link$([char]0xE001)"
    Edit-SpoWordSpan -Segment $Segment -Start $Start -Length $Length -Text $mark

    $ns = Get-SpoWordNamespace -Document $Paragraph.OwnerDocument
    $element = @($Paragraph.SelectNodes('.//w:r/w:t', $ns) | Where-Object { $_.InnerText.Contains($mark) }) | Select-Object -First 1
    if (-not $element) { return }
    $run = $element.ParentNode
    $parent = $run.ParentNode

    $said = $element.InnerText
    $at = $said.IndexOf($mark)
    $before = $said.Substring(0, $at)
    $after = $said.Substring($at + $mark.Length)

    # A link cannot stand in a link, nor where a run is not.
    if ($parent.LocalName -notin 'p', 'sdtContent', 'ins', 'smartTag') {
        $element.InnerText = $before + (@($Piece | ForEach-Object { $_.Text }) -join '') + $after
        return
    }

    # What follows the mark goes into a run of its own, with the same properties.
    $tail = $run.CloneNode($false)
    $properties = $run.SelectSingleNode('w:rPr', $ns)
    if ($properties) { [void]$tail.AppendChild($properties.CloneNode($true)) }
    if ($after) {
        $rest = Add-SpoWordElement -Parent $tail -Name 't'
        Add-SpoWordSpace -Element $rest
        $rest.InnerText = $after
    }
    $following = @()
    for ($next = $element.NextSibling; $next; $next = $next.NextSibling) { $following += $next }
    foreach ($node in $following) { [void]$tail.AppendChild($node) }

    $element.InnerText = $before
    Add-SpoWordSpace -Element $element
    foreach ($one in $Segment) { if ($one.Element -eq $element) { $one.Value = $before } }

    $holder = $Paragraph.OwnerDocument.CreateElement('w', 'p', $script:SpoWordNamespace)
    foreach ($item in $Piece) { Add-SpoWordPiece -Parent $holder -Piece $item -Format $properties }

    $place = $run
    foreach ($node in @($holder.ChildNodes)) {
        [void]$parent.InsertAfter($node, $place)
        $place = $node
    }
    if (@($tail.ChildNodes | Where-Object { $_.LocalName -ne 'rPr' }).Count -gt 0) { [void]$parent.InsertAfter($tail, $place) }
    if (-not $before -and @($run.ChildNodes | Where-Object { $_.LocalName -notin 'rPr', 't' }).Count -eq 0) { [void]$parent.RemoveChild($run) }
}

# Takes away the tabs and spaces an empty value leaves at the end of a line.
function Remove-SpoWordTrailingSpace {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph
    )

    if (-not $PSCmdlet.ShouldProcess('line')) { return }

    $segments = @(Get-SpoWordSegment -Paragraph $Paragraph)
    for ($i = $segments.Count - 1; $i -ge 0; $i--) {
        $element = $segments[$i].Element
        $said = $segments[$i].Value.TrimEnd()
        if (-not $said) {
            [void]$element.ParentNode.RemoveChild($element)
            continue
        }
        if ($said -ne $segments[$i].Value) { $element.InnerText = $said }
        break
    }
}

# Fills the placeholders of one paragraph. Rich text that has the paragraph to
# itself keeps its paragraphs and what is bold, italic or underlined.
function Edit-SpoWordPlaceholder {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph,

        # Takes what stands between the braces and returns Text and Paragraph.
        [Parameter(Mandatory)]
        [scriptblock]$Value,

        [Parameter(Mandatory)]
        [hashtable]$Style
    )

    $segments = @(Get-SpoWordSegment -Paragraph $Paragraph)
    $text = @($segments | ForEach-Object { $_.Value }) -join ''
    $found = @(if ($text.Contains('{{')) { Find-SpoWordPlaceholder -Text $text | Where-Object { $_.Kind -eq 'Value' } })
    if ($found.Count -eq 0) { return [pscustomobject]@{ Count = 0; Filled = 0 } }

    $values = @(foreach ($item in $found) { & $Value $item.Body })
    $filled = @($values | Where-Object { $_.Text }).Count

    # A content control tied to data would put the data back.
    $ns = Get-SpoWordNamespace -Document $Paragraph.OwnerDocument
    $controls = @($Paragraph.SelectNodes('ancestor::w:sdt | .//w:sdt', $ns))
    foreach ($control in $controls) {
        foreach ($tie in @($control.SelectNodes('w:sdtPr/w:dataBinding | w:sdtPr/w:showingPlcHdr', $ns))) {
            [void]$tie.ParentNode.RemoveChild($tie)
        }
    }

    $alone = $found.Count -eq 1 -and -not $text.Remove($found[0].Start, $found[0].Length).Trim(' ') -and @($values[0].Paragraph).Count -gt 0
    if ($alone) {
        $rich = @($values[0].Paragraph)
        if ($null -ne (Get-SpoWordParagraphLevel -Paragraph $Paragraph -Style $Style).ListLevel) {
            # One paragraph, so its list mark stands once.
            $pieces = @(for ($i = 0; $i -lt $rich.Count; $i++) {
                    if ($i -gt 0) { [pscustomobject]@{ Text = "`n" } }
                    $rich[$i].Piece
                })
            Edit-SpoWordContent -Node $Paragraph -Piece $pieces
        }
        else {
            $copies = @($rich | Select-Object -Skip 1 | ForEach-Object { Copy-SpoWordUnit -Node $Paragraph })
            Edit-SpoWordContent -Node $Paragraph -Piece $rich[0].Piece
            $after = $Paragraph
            for ($i = 0; $i -lt $copies.Count; $i++) {
                Edit-SpoWordContent -Node $copies[$i] -Piece $rich[$i + 1].Piece
                # A section ends once.
                foreach ($section in @($copies[$i].SelectNodes('w:pPr/w:sectPr', $ns))) { [void]$section.ParentNode.RemoveChild($section) }
                [void]$after.ParentNode.InsertAfter($copies[$i], $after)
                $after = $copies[$i]
            }
        }
    }
    else {
        for ($i = $found.Count - 1; $i -ge 0; $i--) {
            if ($values[$i].PSObject.Properties['HasLink']?.Value) {
                Edit-SpoWordSpanPiece -Paragraph $Paragraph -Segment $segments -Start $found[$i].Start -Length $found[$i].Length -Piece $values[$i].Piece
            }
            else {
                Edit-SpoWordSpan -Segment $segments -Start $found[$i].Start -Length $found[$i].Length -Text $values[$i].Text
            }
        }
        if ($filled -lt $found.Count) { Remove-SpoWordTrailingSpace -Paragraph $Paragraph }
    }

    [pscustomobject]@{ Count = $found.Count; Filled = $filled }
}

# Fills a paragraph, or a row, a table or a content control and what is in it.
# What has placeholders and none of them filled is taken out.
function Complete-SpoWordNode {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node,

        # The element the copies are held in while they are filled, which may be
        # left empty.
        [Parameter()]
        [AllowNull()]
        $Top,

        [Parameter(Mandatory)]
        [scriptblock]$Value,

        [Parameter(Mandatory)]
        [hashtable]$Style,

        # Elements that stay, filled or not.
        [Parameter()]
        [AllowNull()]
        $Keep
    )

    $count = 0
    $filled = 0
    if ($Node.LocalName -eq 'p') {
        # Text boxes anchored here first, then the paragraph itself.
        $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument
        foreach ($paragraph in @($Node.SelectNodes('.//w:p', $ns)) + @($Node)) {
            $done = Edit-SpoWordPlaceholder -Paragraph $paragraph -Value $Value -Style $Style
            $count += $done.Count
            $filled += $done.Filled
        }
    }
    else {
        foreach ($child in @($Node.ChildNodes | Where-Object { $_ -is [System.Xml.XmlElement] })) {
            $done = Complete-SpoWordNode -Node $child -Top $Top -Value $Value -Style $Style -Keep $Keep
            $count += $done.Count
            $filled += $done.Filled
            if ($child.ParentNode -and $child.LocalName -in 'p', 'tr', 'tbl', 'sdt' -and $done.Count -gt 0 -and $done.Filled -eq 0 -and
                -not ($Keep -and $Keep.Contains($child))) {
                Remove-SpoWordNode -Node $child -Top $Top
            }
        }
    }

    [pscustomobject]@{ Count = $count; Filled = $filled }
}

# Takes an element out, keeping the document one Word opens: a cell ends with a
# paragraph, and nothing that holds paragraphs is left without any.
function Remove-SpoWordNode {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node,

        [Parameter()]
        [AllowNull()]
        $Top
    )

    if (-not $PSCmdlet.ShouldProcess($Node.LocalName)) { return }

    $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument
    $parent = $Node.ParentNode
    # A section break stays where it is.
    if ($Node.LocalName -eq 'p' -and $Node.SelectSingleNode('w:pPr/w:sectPr', $ns)) { return }

    if ($Node.LocalName -eq 'p' -and $parent -ne $Top) {
        $others = @($parent.ChildNodes | Where-Object { $_ -ne $Node -and $_.LocalName -in 'p', 'tbl', 'sdt' })
        if ($others.Count -eq 0) { return }
        if ($parent.LocalName -eq 'tc' -and $others[-1].LocalName -ne 'p') { return }
    }

    [void]$parent.RemoveChild($Node)

    if ($Node.LocalName -eq 'tr' -and $parent.LocalName -eq 'tbl' -and -not $parent.SelectSingleNode('w:tr | w:sdt', $ns)) {
        Remove-SpoWordNode -Node $parent -Top $Top
    }
    elseif ($parent.LocalName -eq 'tc') {
        $others = @($parent.ChildNodes | Where-Object { $_.LocalName -in 'p', 'tbl', 'sdt' })
        if ($others.Count -eq 0 -or $others[-1].LocalName -eq 'tbl') { $null = Add-SpoWordElement -Parent $parent -Name 'p' }
    }
}

# Takes the lines of a block out, once they are written. Bookmarks stay where
# they were, so nothing that points at one is broken.
function Remove-SpoWordRange {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)]
        [object[]]$Element
    )

    if (-not $PSCmdlet.ShouldProcess('block')) { return }

    $ns = Get-SpoWordNamespace -Document $Element[0].OwnerDocument
    $first = $Element[0]
    $parent = $first.ParentNode
    foreach ($node in $Element) {
        foreach ($mark in @($node.SelectNodes('.//w:bookmarkStart | .//w:bookmarkEnd', $ns))) {
            [void]$parent.InsertBefore($mark, $first)
        }
    }

    foreach ($node in $Element) {
        if ($node.LocalName -eq 'p' -and $node.SelectSingleNode('w:pPr/w:sectPr', $ns)) {
            Edit-SpoWordContent -Node $node -Piece @()
        }
        else { [void]$parent.RemoveChild($node) }
    }

    if ($parent.LocalName -eq 'tbl' -and -not $parent.SelectSingleNode('w:tr | w:sdt', $ns)) {
        Remove-SpoWordNode -Node $parent
    }
    elseif ($parent.LocalName -in 'tc', 'sdtContent', 'body') {
        $others = @($parent.ChildNodes | Where-Object { $_.LocalName -in 'p', 'tbl', 'sdt' })
        if ($others.Count -eq 0 -or ($parent.LocalName -eq 'tc' -and $others[-1].LocalName -eq 'tbl')) {
            $null = Add-SpoWordElement -Parent $parent -Name 'p'
        }
    }
}

# A copy of a paragraph, row or table to write into: without bookmarks, comments
# and identifiers that have to be unique.
function Copy-SpoWordUnit {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node
    )

    $copy = Copy-SpoWordParagraph -Paragraph $Node
    $ns = Get-SpoWordNamespace -Document $Node.OwnerDocument
    foreach ($mark in @($copy.SelectNodes('.//w:commentRangeStart | .//w:commentRangeEnd | .//w:r[w:commentReference]', $ns))) {
        [void]$mark.ParentNode.RemoveChild($mark)
    }
    foreach ($id in @($copy.SelectNodes('.//w:sdtPr/w:id', $ns))) { [void]$id.ParentNode.RemoveChild($id) }
    if ($copy.LocalName -eq 'sdt') {
        foreach ($id in @($copy.SelectNodes('w:sdtPr/w:id', $ns))) { [void]$id.ParentNode.RemoveChild($id) }
    }

    foreach ($element in @($copy) + @($copy.SelectNodes('.//*'))) {
        foreach ($attribute in @($element.Attributes | Where-Object { $_.LocalName -in 'paraId', 'textId' })) {
            [void]$element.Attributes.Remove($attribute)
        }
        # A picture has a number of its own in the document.
        if ($element.LocalName -eq 'docPr' -and $element.HasAttribute('id')) {
            $script:SpoWordDrawingId++
            $element.SetAttribute('id', [string]$script:SpoWordDrawingId)
        }
    }

    return $copy
}

# Far above the numbers a template uses.
$script:SpoWordDrawingId = 100000

# The paragraphs for a value that has no place: its heading, then the value, like
# the pattern where there is one.
function New-SpoWordAppendedParagraph {
    [CmdletBinding(SupportsShouldProcess)]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlDocument]$Document,

        [Parameter()]
        [AllowNull()]
        $Pattern,

        [Parameter(Mandatory)]
        [string]$Heading,

        [Parameter(Mandatory)]
        $Value
    )

    if (-not $PSCmdlet.ShouldProcess($Heading)) { return }

    $paragraphs = @($Value.Paragraph)
    if ($paragraphs.Count -eq 0) { $paragraphs = @([pscustomobject]@{ Piece = @([pscustomobject]@{ Text = $Value.Text }) }) }

    for ($i = 0; $i -lt $paragraphs.Count; $i++) {
        $node = if ($Pattern) { Copy-SpoWordUnit -Node $Pattern } else { $Document.CreateElement('w', 'p', $script:SpoWordNamespace) }
        $pieces = @(if ($i -eq 0) { [pscustomobject]@{ Text = "$($Heading): "; Bold = $true } }) + @($paragraphs[$i].Piece)
        Edit-SpoWordContent -Node $node -Piece $pieces
        $node
    }
}
