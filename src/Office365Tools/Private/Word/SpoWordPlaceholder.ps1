<#
    Internal: the placeholders of a Word template. Whoever writes a template
    types them in Word:

      {{Subject}}              the value of the column with that heading
      {{Day:dd.MM.yyyy}}       the value written in a format
      {{#each row}}            from here ...
      {{/each}}                ... to here is repeated for every row
      {{#each row; level from No.; sorted by Day}}
      {{#each row; only where Files}}   only the rows that have a value there
      {{#if Status}} ... {{#else}} ... {{/if}}
                               lines for the rows that have a value in the
                               column, and else those after #else
      {{#if Status is Done}}   or the rows whose value is, or is not, that text
      {{#if Files is not n/a}}
      {{#if rows}} ... {{/if}} what stands around a block, only if it has rows
      {{#without Created}}     a column that is not to be in the document
      {{#empty n/a}}           a text that stands for no value, in every column

    In German: #leer, #je Zeile, Ebene aus, sortiert nach, nur wo, /je, #wenn, ist, ist
    nicht, #sonst, /wenn, Zeilen and #ohne.

    A column is named by its heading or its internal name. Nothing here knows
    what a list or a template is about.
#>

# A name as it is compared: Word likes to change the characters of what is
# typed, such as a hyphen into a dash or three dots into one character.
function ConvertTo-SpoPlaceholderName {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Text
    )

    $any = { param([int[]]$Code) '[' + (-join ($Code | ForEach-Object { [string][char]$_ })) + ']' }
    $name = "$Text".Normalize([System.Text.NormalizationForm]::FormC)
    $name = $name -replace (& $any 0x00AD, 0x200B, 0x200C, 0x200D, 0x2060, 0xFEFF), ''
    $name = $name -replace (& $any 0x2010, 0x2011, 0x2012, 0x2013, 0x2014, 0x2015, 0x2212), '-'
    $name = $name -replace (& $any 0x2018, 0x2019, 0x201A, 0x2032), "'"
    $name = $name -replace (& $any 0x201C, 0x201D, 0x201E, 0x2033), '"'
    $name = $name.Replace([string][char]0x2026, '...')

    # \s takes a no-break space too.
    return ($name -replace '\s+', ' ').Trim().ToLowerInvariant()
}

# What stands between the braces: a column, or an instruction.
function ConvertFrom-SpoWordDirective {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Body
    )

    $said = $Body.Trim()
    $result = [ordered]@{
        Kind = 'Value'; Body = $said; LevelBy = ''; SortBy = @(); Where = @(); Name = @()
        Condition = ''; Whole = ''; Operator = ''; Expected = ''; Rows = $false
    }
    $split = { param([string]$Text, [string]$By) @($Text -split $By | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }

    if ($said -match '^#\s*(je|each)(?![\p{L}\p{Nd}])(\s+(zeile|row)(?![\p{L}\p{Nd}]))?(?<options>.*)$') {
        $result.Kind = 'Start'
        $options = $Matches['options'].Trim(' ', ';', ',')
        foreach ($chunk in [regex]::Split($options, '(?i)[\s;,]+(?=(?:ebene aus|level from|sortiert nach|sorted by|nur wo|only where)\s)')) {
            $one = $chunk.Trim(' ', ';', ',')
            if (-not $one) { continue }
            if ($one -match '^(ebene aus|level from)\s+(?<name>.+)$') { $result.LevelBy = $Matches['name'].Trim() }
            elseif ($one -match '^(sortiert nach|sorted by)\s+(?<names>.+)$') { $result.SortBy = & $split $Matches['names'] ',' }
            elseif ($one -match '^(nur wo|only where)\s+(?<names>.+)$') { $result.Where = & $split $Matches['names'] ',' }
            else { $result.Kind = 'Unknown' }
        }
    }
    elseif ($said -match '^/\s*(je|each)$') { $result.Kind = 'End' }
    elseif ($said -match '^#\s*(wenn|if)\s+(?<name>.+)$') {
        $result.Kind = 'If'
        $whole = $Matches['name'].Trim()
        $result.Whole = $whole
        $result.Condition = $whole
        $result.Rows = $whole -match '^(zeilen|rows)$'

        # A column and what its value is or is not, as it reads at the first "is".
        # A column that has "is" in its name is looked for where the columns are
        # known, as Resolve-SpoWordPlan does.
        $first = if (-not $result.Rows) { Get-SpoWordComparison -Text $whole | Select-Object -First 1 }
        if ($first) {
            $result.Condition = $first.Column
            $result.Operator = $first.Operator
            $result.Expected = $first.Expected
        }
    }
    elseif ($said -match '^#\s*(sonst|else)$') { $result.Kind = 'Else' }
    elseif ($said -match '^/\s*(wenn|if)$') { $result.Kind = 'EndIf' }
    elseif ($said -match '^#\s*(ohne|without)\s+(?<names>.+)$') {
        $result.Kind = 'Without'
        # A semicolon where a name holds a comma.
        $names = $Matches['names']
        $result.Name = & $split $names $(if ($names.Contains(';')) { ';' } else { ',' })
    }
    elseif ($said -match '^#\s*(leer|empty)\s+(?<values>.+)$') {
        $result.Kind = 'Empty'
        # A semicolon where a text holds a comma.
        $values = $Matches['values']
        $result.Name = @(& $split $values $(if ($values.Contains(';')) { ';' } else { ',' }) | ForEach-Object { Get-SpoWordUnquoted -Text $_ } | Where-Object { $_ })
    }
    elseif ($said -match '^[#/]' -or -not $said) { $result.Kind = 'Unknown' }

    [pscustomobject]$result
}

# A text without the quotes that stand around the whole of it, straight or curly.
function Get-SpoWordUnquoted {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Text
    )

    $said = $Text.Trim()
    if ($said -match '^(?:"(?<q>.*)"|''(?<q>.*)''|[\u201C\u201E](?<q>.*)[\u201C\u201D]|[\u2018\u201A](?<q>.*)[\u2018\u2019])$') { return $Matches['q'] }
    return $said
}

# The ways a condition can be read as a column and what its value is or is not,
# one for each "is" or "is not" in it ("ist" and "ist nicht" in German), from the
# first. The text asked for may be in quotes.
function Get-SpoWordComparison {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Text
    )

    foreach ($match in [regex]::Matches($Text, '(?<=\S)\s+(?<is>ist\s+nicht|is\s+not|ist|is)\s+(?=\S)', 'IgnoreCase')) {
        $column = $Text.Substring(0, $match.Index).Trim()
        $value = $Text.Substring($match.Index + $match.Length).Trim()
        $value = Get-SpoWordUnquoted -Text $value
        [pscustomobject]@{
            Column   = $column
            Operator = $(if ($match.Groups['is'].Value -match 'nicht|not') { 'IsNot' } else { 'Is' })
            Expected = $value
        }
    }
}

# The text of a paragraph in the pieces Word keeps it in, with where each begins.
# A text box anchored in the paragraph has paragraphs of its own.
function Get-SpoWordSegment {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Paragraph
    )

    $at = 0
    foreach ($run in (Get-SpoWordRun -Node $Paragraph)) {
        if ((Find-SpoWordAncestor -Node $run -Name 'p') -ne $Paragraph) { continue }
        foreach ($child in $run.ChildNodes) {
            $value = switch ($child.LocalName) {
                't' { $child.InnerText }
                'tab' { "`t" }
                'br' { "`n" }
                'cr' { "`n" }
                'noBreakHyphen' { '-' }
            }
            if ($null -eq $value) { continue }
            [pscustomobject]@{ Element = $child; Start = $at; Value = [string]$value }
            $at += ([string]$value).Length
        }
    }
}

# The placeholders of a text, in the order they stand, with where each is.
function Find-SpoWordPlaceholder {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Text
    )

    foreach ($match in [regex]::Matches($Text, '\{\{(?<body>[^{}]*)\}\}')) {
        $found = ConvertFrom-SpoWordDirective -Body $match.Groups['body'].Value
        $found | Add-Member -NotePropertyName Start -NotePropertyValue $match.Index
        $found | Add-Member -NotePropertyName Length -NotePropertyValue $match.Length
        $found
    }
}

# What a block takes in: elements side by side, from the one holding its first
# marker to the one holding its last. Markers in two cells of a table take in
# whole rows. Nothing when the two do not belong together.
function Get-SpoWordBlockRange {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Start,

        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$End
    )

    if ($Start -eq $End) { return [pscustomobject]@{ First = $Start; Last = $Start } }

    $above = [System.Collections.Generic.List[object]]::new()
    for ($node = $Start; $node; $node = $node.ParentNode) { $above.Add($node) }
    $common = $End
    while ($common -and -not $above.Contains($common)) { $common = $common.ParentNode }

    # Both in one row.
    if ($common.LocalName -eq 'tr') { return [pscustomobject]@{ First = $common; Last = $common } }

    $first = $Start
    while ($first.ParentNode -ne $common) { $first = $first.ParentNode }
    $last = $End
    while ($last.ParentNode -ne $common) { $last = $last.ParentNode }

    if ($common.LocalName -ne 'tbl' -and ($first -ne $Start -or $last -ne $End)) { return }

    return [pscustomobject]@{ First = $first; Last = $last }
}

# The elements of a range, in order.
function Get-SpoWordRangeElement {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        $Range
    )

    for ($node = $Range.First; $node; $node = $node.NextSibling) {
        if ($node -is [System.Xml.XmlElement]) { $node }
        if ($node -eq $Range.Last) { break }
    }
}

# A paragraph, or the paragraphs inside a row, a table or a content control.
function Get-SpoWordInnerParagraph {
    [CmdletBinding()]
    [OutputType([System.Xml.XmlElement])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlElement]$Node
    )

    if ($Node.LocalName -eq 'p') { $Node }
    $Node.SelectNodes('.//w:p', (Get-SpoWordNamespace -Document $Node.OwnerDocument))
}

# Everything a template says in braces: its blocks, the values in and outside
# them, the columns it leaves out, and what is wrong with it.
function Get-SpoWordPlan {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        # The file as Read-SpoWordDocument returns it.
        [Parameter(Mandatory)]
        $Document
    )

    $blocks = [System.Collections.Generic.List[object]]::new()
    $values = [System.Collections.Generic.List[object]]::new()
    $without = [System.Collections.Generic.List[string]]::new()
    $empty = [System.Collections.Generic.List[string]]::new()
    $directives = [System.Collections.Generic.List[object]]::new()
    $problems = [System.Collections.Generic.List[string]]::new()
    $short = { param([string]$Text) $one = ($Text -replace '\s+', ' ').Trim(); if ($one.Length -gt 60) { $one.Substring(0, 57) + '...' } else { $one } }

    $open = $null
    # The conditions begun and not yet ended, and those ended.
    $begun = [System.Collections.Generic.List[object]]::new()
    $ended = [System.Collections.Generic.List[object]]::new()
    $made = 0
    foreach ($name in @($Document.Part.Keys | Where-Object { $_ -notin 'word/styles.xml', 'word/numbering.xml' })) {
        $ns = Get-SpoWordNamespace -Document $Document.Part[$name]

        foreach ($paragraph in $Document.Part[$name].SelectNodes('//w:p', $ns)) {
            $text = @(Get-SpoWordSegment -Paragraph $paragraph | ForEach-Object { $_.Value }) -join ''
            if ($text -notmatch '\{\{|\}\}') { continue }

            $found = @(Find-SpoWordPlaceholder -Text $text)
            $rest = $text
            for ($i = $found.Count - 1; $i -ge 0; $i--) { $rest = $rest.Remove($found[$i].Start, $found[$i].Length) }
            if ($rest -match '\{\{|\}\}') { $problems.Add((Get-O365String 'Word.Template.Incomplete' (& $short $text))) }

            foreach ($item in $found) {
                $written = "{{$($item.Body)}}"
                if ($item.Kind -eq 'Value') {
                    $values.Add([pscustomobject]@{ Paragraph = $paragraph; Body = $item.Body; Block = 0 })
                    continue
                }
                if ($item.Kind -eq 'Unknown') {
                    $problems.Add((Get-O365String 'Word.Template.UnknownMarker' $written))
                    continue
                }

                $directives.Add($paragraph)
                if ($item.Kind -eq 'Without') {
                    foreach ($column in $item.Name) { $without.Add($column) }
                }
                elseif ($item.Kind -eq 'Empty') {
                    foreach ($text in $item.Name) { $empty.Add($text) }
                }
                elseif ($name -ne 'word/document.xml') {
                    $problems.Add((Get-O365String 'Word.Template.MarkerOutsideText' $written))
                }
                elseif ($item.Kind -eq 'If') {
                    $made++
                    $begun.Add([pscustomobject]@{
                            Number = $made; Written = $written; Column = $item.Condition; Rows = $item.Rows
                            Whole = $item.Whole; Operator = $item.Operator; Expected = $item.Expected
                            If = $paragraph; Else = $null; End = $null
                        })
                }
                elseif ($item.Kind -eq 'Else') {
                    if ($begun.Count -eq 0) { $problems.Add((Get-O365String 'Word.Template.NoIf' $written)) }
                    elseif ($begun[-1].Else) { $problems.Add((Get-O365String 'Word.Template.TwoElse' $begun[-1].Written)) }
                    else { $begun[-1].Else = $paragraph }
                }
                elseif ($item.Kind -eq 'EndIf') {
                    if ($begun.Count -eq 0) { $problems.Add((Get-O365String 'Word.Template.NoIf' $written)) }
                    else {
                        $begun[-1].End = $paragraph
                        $ended.Add($begun[-1])
                        $begun.RemoveAt($begun.Count - 1)
                    }
                }
                elseif ($item.Kind -eq 'Start') {
                    if ($open) { $problems.Add((Get-O365String 'Word.Template.Nested' $written)) }
                    else {
                        $open = [pscustomobject]@{
                            Start = $paragraph; LevelBy = $item.LevelBy; SortBy = @($item.SortBy); Where = @($item.Where)
                        }
                    }
                }
                elseif (-not $open) {
                    $problems.Add((Get-O365String 'Word.Template.NoStart' $written))
                }
                else {
                    $range = Get-SpoWordBlockRange -Start $open.Start -End $paragraph
                    if (-not $range) { $problems.Add((Get-O365String 'Word.Template.Apart')) }
                    else {
                        $blocks.Add([pscustomobject]@{
                                Number  = $blocks.Count + 1
                                Start   = $open.Start
                                End     = $paragraph
                                Range   = $range
                                LevelBy = $open.LevelBy
                                SortBy  = $open.SortBy
                                Where   = $open.Where
                            })
                    }
                    $open = $null
                }
            }
        }
    }
    if ($open) { $problems.Add((Get-O365String 'Word.Template.NoEnd')) }
    foreach ($frame in $begun) { $problems.Add((Get-O365String 'Word.Template.NoEndIf' $frame.Written)) }

    # Which block each value stands in.
    $inside = @{}
    foreach ($block in $blocks) {
        foreach ($element in (Get-SpoWordRangeElement -Range $block.Range)) {
            foreach ($paragraph in (Get-SpoWordInnerParagraph -Node $element)) {
                if ($inside.ContainsKey($paragraph) -and $inside[$paragraph] -ne $block.Number) {
                    $problems.Add((Get-O365String 'Word.Template.Overlap'))
                }
                $inside[$paragraph] = $block.Number
            }
        }
    }
    foreach ($value in $values) {
        if ($inside.ContainsKey($value.Paragraph)) { $value.Block = $inside[$value.Paragraph] }
    }

    $conditions = @(Get-SpoWordCondition -Frame $ended.ToArray() -Block $blocks.ToArray() -Inside $inside -Problem $problems)

    [pscustomobject]@{
        Block     = $blocks.ToArray()
        Value     = $values.ToArray()
        Without   = $without.ToArray()
        Empty     = @($empty | Select-Object -Unique)
        Condition = $conditions
        Directive = $directives.ToArray()
        Problem   = @($problems | Select-Object -Unique)
    }
}

# The conditions of a template that can be kept: each with the lines of its
# markers, the block it is in, or else the blocks it surrounds. What cannot be
# kept is said in Problem.
function Get-SpoWordCondition {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Frame,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Block,

        # Paragraph to the number of the block it is in.
        [Parameter(Mandatory)]
        [hashtable]$Inside,

        # What is wrong is added to it.
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [System.Collections.Generic.List[string]]$Problem
    )

    foreach ($one in $Frame) {
        $lines = @($one.If, $one.Else, $one.End | Where-Object { $_ })

        # The markers stand in lines of their own, side by side.
        $alone = $true
        for ($i = 0; $i -lt $lines.Count; $i++) {
            for ($j = $i + 1; $j -lt $lines.Count; $j++) { if ($lines[$i] -eq $lines[$j]) { $alone = $false } }
            if (-not (Test-SpoWordBlank -Node $lines[$i])) { $alone = $false }
        }
        if (-not $alone) {
            $Problem.Add((Get-O365String 'Word.Template.ConditionLine' $one.Written))
            continue
        }
        if (@($lines | Where-Object { $_.ParentNode -ne $one.If.ParentNode }).Count -gt 0) {
            $Problem.Add((Get-O365String 'Word.Template.ConditionApart' $one.Written))
            continue
        }

        $owner = 0
        $surrounds = @()
        if ($one.Rows) {
            if ($Inside.ContainsKey($one.If)) {
                $Problem.Add((Get-O365String 'Word.Template.RowsInBlock' $one.Written))
                continue
            }
            $between = [System.Collections.Generic.HashSet[object]]::new()
            for ($node = $one.If.NextSibling; $node -and $node -ne $one.End; $node = $node.NextSibling) {
                if ($node -is [System.Xml.XmlElement]) {
                    foreach ($paragraph in (Get-SpoWordInnerParagraph -Node $node)) { $null = $between.Add($paragraph) }
                }
            }
            $surrounds = @($Block | Where-Object { $between.Contains($_.Start) } | ForEach-Object { $_.Number })
            if ($surrounds.Count -eq 0) {
                $Problem.Add((Get-O365String 'Word.Template.RowsNoBlock' $one.Written))
                continue
            }
        }
        else {
            if (-not $Inside.ContainsKey($one.If) -or @($lines | Where-Object { -not $Inside.ContainsKey($_) -or $Inside[$_] -ne $Inside[$one.If] }).Count -gt 0) {
                $Problem.Add((Get-O365String 'Word.Template.ConditionOutside' $one.Written))
                continue
            }
            $owner = $Inside[$one.If]
            $first = @($Block | Where-Object { $_.Number -eq $owner })[0].Range.First
            if ($first.ParentNode -ne $one.If.ParentNode) {
                $Problem.Add((Get-O365String 'Word.Template.ConditionApart' $one.Written))
                continue
            }
        }

        [pscustomobject]@{
            Number    = $one.Number
            Written   = $one.Written
            Column    = $one.Column
            Whole     = $one.Whole
            Operator  = $one.Operator
            Expected  = $one.Expected
            Rows      = $one.Rows
            Block     = $owner
            Surrounds = $surrounds
            IfLine    = $one.If
            ElseLine  = $one.Else
            EndLine   = $one.End
        }
    }
}

# The column a name means: a heading or an internal name of the view's columns,
# or else of the list's others. Ambiguous names several.
function Find-SpoPlaceholderColumn {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Name,

        # Name, Heading and InView of every column there is.
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Column
    )

    $key = ConvertTo-SpoPlaceholderName -Text $Name
    if (-not $key) { return }

    foreach ($try in @(
            @{ InView = $true; By = 'Heading' }, @{ InView = $true; By = 'Name' },
            @{ InView = $false; By = 'Name' }, @{ InView = $false; By = 'Heading' })) {
        $found = @($Column | Where-Object { $_.InView -eq $try.InView -and (ConvertTo-SpoPlaceholderName -Text $_.($try.By)) -eq $key })
        if ($found.Count -gt 1) {
            $title = @($found | Where-Object { $_.Name -eq 'Title' })
            if ($title.Count -ne 1) { return [pscustomobject]@{ Name = ''; Ambiguous = $true } }
            $found = $title
        }
        if ($found.Count -eq 1) { return [pscustomobject]@{ Name = $found[0].Name; Ambiguous = $false } }
    }
}

# The names of a template turned into the list's columns. What names no column is
# a problem.
function Resolve-SpoWordPlan {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        $Plan,

        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Column
    )

    $unknown = [System.Collections.Generic.List[string]]::new()
    $ambiguous = [System.Collections.Generic.List[string]]::new()
    $find = {
        param([string]$Name)
        $found = Find-SpoPlaceholderColumn -Name $Name -Column $Column
        if (-not $found) { $unknown.Add($Name) }
        elseif ($found.Ambiguous) { $ambiguous.Add($Name) }
        else { return $found.Name }
    }

    # By what stands between the braces: the column, and the format after a colon.
    # Case counts there: MM is a month and mm a minute.
    $value = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::Ordinal)
    foreach ($body in @($Plan.Value | ForEach-Object { $_.Body } | Select-Object -Unique)) {
        $split = @(-1) + @(for ($at = $body.IndexOf(':'); $at -ge 0; $at = $body.IndexOf(':', $at + 1)) { $at })
        $done = $false
        foreach ($at in $split) {
            $name = if ($at -lt 0) { $body } else { $body.Substring(0, $at) }
            $format = if ($at -lt 0) { '' } else { $body.Substring($at + 1).Trim() }
            $found = Find-SpoPlaceholderColumn -Name $name -Column $Column
            if (-not $found) { continue }
            if ($found.Ambiguous) { $ambiguous.Add($name) }
            else { $value[$body] = [pscustomobject]@{ Column = $found.Name; Format = $format } }
            $done = $true
            break
        }
        if (-not $done) { $unknown.Add($body) }
    }

    $level = @{}
    $sort = @{}
    $where = @{}
    foreach ($block in $Plan.Block) {
        $level[$block.Number] = if ($block.LevelBy) { "$(& $find $block.LevelBy)" } else { '' }
        $sort[$block.Number] = @(foreach ($name in $block.SortBy) { & $find $name })
        $where[$block.Number] = @(foreach ($name in $block.Where) { & $find $name })
    }
    # Number to the column a condition looks at, and what it asks of its value.
    $condition = @{}
    foreach ($one in $Plan.Condition) {
        if ($one.Rows) { continue }
        # The whole of it may be a column, one that has "is" in its name; else the
        # first reading that names a column; else the first, to say what is missing.
        $read = [pscustomobject]@{ Column = $one.Whole; Operator = ''; Expected = '' }
        if (-not (Find-SpoPlaceholderColumn -Name $one.Whole -Column $Column)) {
            $ways = @(Get-SpoWordComparison -Text $one.Whole)
            $read = @($ways | Where-Object { Find-SpoPlaceholderColumn -Name $_.Column -Column $Column }) | Select-Object -First 1
            if (-not $read) { $read = $ways | Select-Object -First 1 }
            if (-not $read) { $read = [pscustomobject]@{ Column = $one.Whole; Operator = ''; Expected = '' } }
        }
        $condition[$one.Number] = [pscustomobject]@{
            Column = "$(& $find $read.Column)"; Operator = $read.Operator; Expected = $read.Expected
        }
    }
    # A column left out that the view does not have is not printed anyway: that is
    # said, but is no fault.
    $absent = [System.Collections.Generic.List[string]]::new()
    $inView = @($Column | Where-Object { $_.InView })
    $without = @(foreach ($name in $Plan.Without) {
            $found = Find-SpoPlaceholderColumn -Name $name -Column $inView
            if (-not $found) { $absent.Add($name) }
            elseif ($found.Ambiguous) { $ambiguous.Add($name) }
            else { $found.Name }
        })

    $problems = @(
        if ($unknown.Count -gt 0) {
            Get-O365String 'Word.Template.UnknownColumn' (@($unknown | Select-Object -Unique) -join ', ') `
            (@($Column | Where-Object { $_.InView } | ForEach-Object { $_.Heading }) -join ', ')
        }
        if ($ambiguous.Count -gt 0) {
            Get-O365String 'Word.Template.AmbiguousColumn' (@($ambiguous | Select-Object -Unique) -join ', ')
        }
    )

    [pscustomobject]@{
        Value     = $value
        LevelBy   = $level
        SortBy    = $sort
        Where     = $where
        Condition = $condition
        Without   = @($without | Where-Object { $_ } | Select-Object -Unique)
        Absent    = @($absent | Select-Object -Unique)
        Problem   = $problems
    }
}

# The content controls nobody has typed into: Word shows their hint where the
# document should say something.
function Get-SpoWordUnfilled {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        $Document
    )

    $names = foreach ($name in @($Document.Part.Keys | Where-Object { $_ -notin 'word/styles.xml', 'word/numbering.xml' })) {
        $ns = Get-SpoWordNamespace -Document $Document.Part[$name]
        foreach ($control in $Document.Part[$name].SelectNodes('//w:sdt[w:sdtPr/w:showingPlcHdr]', $ns)) {
            if ($control.SelectSingleNode('w:sdtPr/w:docPartObj', $ns)) { continue }
            $content = $control.SelectSingleNode('w:sdtContent', $ns)
            $said = if ($content) { (@($content.SelectNodes('.//w:t', $ns) | ForEach-Object { $_.InnerText }) -join '').Trim() }
            if ("$said".Contains('{{')) { continue }
            $title = $control.SelectSingleNode('w:sdtPr/w:alias/@w:val', $ns)
            if (-not $title -or -not $title.Value) { $title = $control.SelectSingleNode('w:sdtPr/w:tag/@w:val', $ns) }
            if ($title -and $title.Value) { $title.Value } elseif ($said) { $said }
        }
    }

    $names | Select-Object -Unique
}
