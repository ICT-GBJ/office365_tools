<#
    The Word output of "SharePoint list to PDF": asks for the template, for what
    goes into which of its places, and for what only a person knows, then makes
    the PDF. Dot-sourced by Invoke-ListToPdf.ps1 when that output is chosen.

    Nothing here knows what a list or a template is about. The places come out of
    the template and the columns out of the view; the choices are kept in the
    person's own folder and offered again.

    Uses Get-LauncherString, Write-Problem, Read-Choice, Read-YesNo and
    Complete-ToolExport of the script that dot-sources it, and its -NoPrompt.
    The work itself is the module's.
#>

# Where the choices for one template and one list are kept.
function Get-MappingPath {
    param(
        [Parameter(Mandatory)]
        [string]$TemplatePath,

        [Parameter(Mandatory)]
        [string]$List
    )

    $safe = { param([string]$Name) [regex]::Replace($Name, '[<>:"/\\|?*\x00-\x1f]', '-').Trim(' ', '.') }
    $name = '{0} - {1}.xml' -f (& $safe ([System.IO.Path]::GetFileNameWithoutExtension($TemplatePath))), (& $safe $List)

    return (Join-Path (Join-Path (Get-O365SettingsFolder) 'mappings') $name)
}

# Asks for the template until one can be had, or nothing is typed.
function Read-Template {
    while ($true) {
        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Question')) -ForegroundColor Cyan
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Help')) -ForegroundColor Gray
        $address = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Prompt')))".Trim().Trim('"')
        if (-not $address) { return }

        try {
            $path = Save-SpoTemplate -Address $address
            $null = Get-SpoTemplatePlace -Path $path
            return $path
        }
        catch {
            Clear-O365PendingInput
            Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Yellow
        }
    }
}

# A text on one line, cut when it is long.
function Format-ShortText {
    param(
        [string]$Text,
        [int]$Most = 60
    )

    $one = $Text -replace '\r?\n', ' / '
    if ($one.Length -gt $Most) { return $one.Substring(0, $Most - 3) + '...' }
    return $one
}

# A paragraph of a section as it is shown: the number to type here, the number
# Word shows in front of it, its text and its style.
function Format-TemplateLine {
    param(
        [Parameter(Mandatory)]
        $Line
    )

    return ('{0,4}  {1,-6} {2}  [{3}]' -f $Line.Index, $Line.Label, (Format-ShortText -Text (@($Line.Part) -join ' | ')), $Line.Style)
}

# The headings of a section, as Word's navigation pane lists them: the
# paragraphs in a heading style, or else those of a numbered list. Each has the
# Key a person types for it: Word's number, or a count of the headings where
# those numbers are missing or not told apart.
function Get-SectionHeading {
    param(
        [object[]]$Line
    )

    $by = 'Level'
    $found = @($Line | Where-Object { $null -ne $_.Level })
    if ($found.Count -eq 0) {
        $by = 'ListLevel'
        $found = @($Line | Where-Object { $null -ne $_.ListLevel -and "$($_.Label)" -match '[\p{L}\p{Nd}]' })
    }
    if ($found.Count -eq 0) { return }

    $numbers = @($found | ForEach-Object { "$($_.Label)".Trim().TrimEnd('.', ')', ':') })
    $usable = @($numbers | Where-Object { $_ -match '^[\p{L}\p{Nd}.]+$' } | Sort-Object -Unique).Count -eq $found.Count

    for ($i = 0; $i -lt $found.Count; $i++) {
        $key = if ($usable) { $numbers[$i] } else { "$($i + 1)" }
        [pscustomobject]@{
            Index = $found[$i].Index
            Depth = $found[$i].$by
            Key   = $key
            Shown = $(if ($usable) { $found[$i].Label } else { "$($key))" })
            Text  = $found[$i].Text
        }
    }
}

# The last paragraph under a heading: the one before the next heading that is
# not below it.
function Get-HeadingEnd {
    param(
        [object[]]$Heading,
        $Of,
        [int]$Count
    )

    $next = @($Heading | Where-Object { $_.Index -gt $Of.Index -and $_.Depth -le $Of.Depth }) | Select-Object -First 1
    if ($next) { return $next.Index - 1 }
    return $Count
}

# Headings typed as 6, 7.1 or 6-7: the first and last paragraph they take in,
# everything under them included. Nothing for a number no heading has.
function ConvertFrom-HeadingRange {
    param(
        [string]$Text,
        [object[]]$Heading,
        [int]$Count
    )

    $match = [regex]::Match($Text, '^\s*(?<from>[^\s-]+)(\s*-\s*(?<to>[^\s-]+))?\s*$')
    if (-not $match.Success) { return }

    $find = {
        param([string]$Number)
        $wanted = $Number.TrimEnd('.', ')', ':')
        @($Heading | Where-Object { $_.Key -eq $wanted }) | Select-Object -First 1
    }
    $from = & $find $match.Groups['from'].Value
    $to = if ($match.Groups['to'].Success) { & $find $match.Groups['to'].Value } else { $from }
    if (-not $from -or -not $to -or $to.Index -lt $from.Index) { return }

    return [pscustomobject]@{ First = $from.Index; Last = Get-HeadingEnd -Heading $Heading -Of $to -Count $Count }
}

# The headings that take in a run of paragraphs, as first and last; nothing
# when the run does not consist of whole headings.
function Get-HeadingRange {
    param(
        [object[]]$Heading,
        [int]$First,
        [int]$Last,
        [int]$Count
    )

    $within = @($Heading | Where-Object { $_.Index -ge $First -and $_.Index -le $Last })
    if ($within.Count -eq 0 -or $within[0].Index -ne $First) { return }
    $top = @($within | Where-Object { $_.Depth -le $within[0].Depth }) | Select-Object -Last 1
    if ((Get-HeadingEnd -Heading $Heading -Of $top -Count $Count) -ne $Last) { return }

    return [pscustomobject]@{ From = $within[0]; To = $top }
}

# A run of paragraphs, named by its headings where it is made of whole ones.
function Format-Range {
    param(
        $Section,
        [int]$First,
        [int]$Last
    )

    $headings = @(Get-SectionHeading -Line $Section.Line)
    $range = Get-HeadingRange -Heading $headings -First $First -Last $Last -Count @($Section.Line).Count
    if ($range) {
        if ($range.From.Index -eq $range.To.Index) { return Get-LauncherString 'ListPdf.Word.Shown.Heading' $range.From.Shown }
        return Get-LauncherString 'ListPdf.Word.Shown.Headings' $range.From.Shown $range.To.Shown
    }
    if ($First -eq $Last) { return Get-LauncherString 'ListPdf.Word.Name.Paragraph' $First }
    return Get-LauncherString 'ListPdf.Word.Shown.Paragraphs' "$First-$Last"
}

# One paragraph, named by the heading it is or stands under.
function Format-ParagraphName {
    param(
        $Section,
        [int]$Index
    )

    $above = @(Get-SectionHeading -Line $Section.Line | Where-Object { $_.Index -le $Index }) | Select-Object -Last 1
    if (-not $above) { return Get-LauncherString 'ListPdf.Word.Name.Paragraph' $Index }
    if ($above.Index -eq $Index) { return Get-LauncherString 'ListPdf.Word.Shown.Heading' $above.Shown }
    return Get-LauncherString 'ListPdf.Word.Name.Under' $above.Shown ($Index - $above.Index)
}

# A section as it is offered: the name of its bookmark and what it holds.
function Format-SectionOffer {
    param(
        $Section
    )

    $headings = @(Get-SectionHeading -Line $Section.Line)
    if ($headings.Count -gt 1) {
        $top = @($headings | Where-Object { $_.Depth -le $headings[0].Depth }) | Select-Object -Last 1
        return Get-LauncherString 'ListPdf.Word.List.Headed' $Section.Name `
            "$($headings[0].Shown) $(Format-ShortText -Text $headings[0].Text -Most 30)" "$($top.Shown) $(Format-ShortText -Text $top.Text -Most 30)"
    }
    if (@($Section.Line).Count -eq 1) { return Get-LauncherString 'ListPdf.Word.List.One' $Section.Name (Format-ShortText -Text $Section.Line[0].Text -Most 40) }

    return Get-LauncherString 'ListPdf.Word.List.Plain' $Section.Name @($Section.Line).Count
}

# Numbers typed as 2,5-7: the numbers from 1 to -Count, or nothing for an answer
# that is not such a list.
function ConvertFrom-NumberList {
    param(
        [string]$Text,
        [int]$Count
    )

    $numbers = foreach ($item in ($Text -split '[,;\s]+' | Where-Object { $_ })) {
        $match = [regex]::Match($item, '^(?<from>\d{1,4})(-(?<to>\d{1,4}))?$')
        if (-not $match.Success) { return }
        $from = [int]$match.Groups['from'].Value
        $to = if ($match.Groups['to'].Success) { [int]$match.Groups['to'].Value } else { $from }
        if ($from -lt 1 -or $to -gt $Count -or $from -gt $to) { return }
        $from..$to
    }

    return @($numbers | Sort-Object -Unique)
}

# The heading of a column, for showing it.
function Get-ColumnHeading {
    param(
        [object[]]$Column,
        [string]$Name
    )

    $found = @($Column | Where-Object { $_.Name -eq $Name })
    if ($found.Count -gt 0) { return $found[0].Heading }
    return $Name
}

# What a place gets, in a few words.
function Format-FieldChoice {
    param(
        $Field,
        [object[]]$Column
    )

    if (-not $Field -or $Field.Source -eq 'Keep') { return Get-LauncherString 'ListPdf.Word.Shown.Keep' }
    if ($Field.Source -eq 'Ask') { return Get-LauncherString 'ListPdf.Word.Shown.Ask' }

    $text = if ($Field.Source -eq 'Today') { Get-LauncherString 'ListPdf.Word.Shown.Today' }
    else { Get-LauncherString 'ListPdf.Word.Shown.Column' (Get-ColumnHeading -Column $Column -Name $Field.Column) }
    if ($Field.Confirm) { $text = Get-LauncherString 'ListPdf.Word.Shown.Confirm' $text }

    return $text
}

function Format-SectionChoice {
    param(
        $Section,

        # The section of the template the choices are about.
        $Place
    )

    $said = @()
    if ($Section) {
        foreach ($block in ($Section.Block | Sort-Object -Property First)) {
            $range = Format-Range -Section $Place -First $block.First -Last $block.Last
            $said += if ($block.Source -eq 'Rows') { Get-LauncherString 'ListPdf.Word.Shown.Rows' $range }
            else { Get-LauncherString 'ListPdf.Word.Shown.Typed' $range }
        }
        if (@($Section.Ask).Count -gt 0) {
            $names = @($Section.Ask | ForEach-Object { Format-ParagraphName -Section $Place -Index $_ }) -join ', '
            $said += Get-LauncherString 'ListPdf.Word.Shown.Asked' $names
        }
    }
    if ($said.Count -eq 0) { return Get-LauncherString 'ListPdf.Word.Shown.Keep' }

    return ($said -join '; ')
}

# What goes into one field. Changes the mapping.
function Edit-FieldChoice {
    param(
        $Mapping,
        $Place,
        [object[]]$Column
    )

    $now = @($Mapping.Field | Where-Object { $_.Name -eq $Place.Name }) | Select-Object -First 1
    $sources = 'Keep', 'Ask', 'Column', 'Today'
    $default = if ($now) { [array]::IndexOf([string[]]$sources, $now.Source) } else { 1 }

    $shown = $Place.Text -replace '\r?\n', ' / '
    $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Field.Question' $Place.Name $shown) -Default $default -Option @(
        (Get-LauncherString 'ListPdf.Word.Field.Keep')
        (Get-LauncherString 'ListPdf.Word.Field.Ask')
        (Get-LauncherString 'ListPdf.Word.Field.Column')
        (Get-LauncherString 'ListPdf.Word.Field.Today'))

    $choice = [pscustomobject]@{ Name = $Place.Name; Source = $sources[$picked]; Column = ''; Confirm = $false }
    if ($choice.Source -eq 'Column') {
        $at = 0
        if ($now -and $now.Column) { $at = [Math]::Max(0, [array]::IndexOf([string[]]@($Column.Name), $now.Column)) }
        $index = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Column.Question') -Default $at -Option @($Column.Heading)
        $choice.Column = $Column[$index].Name
    }
    if ($choice.Source -in 'Column', 'Today') {
        $choice.Confirm = Read-YesNo -Question (Get-LauncherString 'ListPdf.Word.Field.Confirm')
    }

    $Mapping.Field = @($Mapping.Field | Where-Object { $_.Name -ne $Place.Name }) + $choice
}

# What the lines of a repeated block take: a mapping line for each line that is
# to be written.
function Read-BlockLine {
    param(
        [object[]]$Line,
        [object[]]$Column,

        [ValidateSet('Rows', 'Typed')]
        [string]$Source
    )

    # A template often shows one pattern line several times over. Writing such a
    # line twice would repeat its values, so a line like one answered before is
    # offered to be left out, and its parts the same choices if it is filled.
    $before = @{}
    foreach ($there in $Line) {
        # An empty line is a spacer, repeated with the block.
        if (-not $there.Text.Trim()) { continue }

        Write-Host ''
        Write-Host (Format-TemplateLine -Line $there) -ForegroundColor White
        $like = $before["$($there.Style)|$($there.Text)"]
        $parts = @($there.Part)

        # With one part, the line and its part are one question.
        $fill = @((Get-LauncherString 'ListPdf.Word.Line.Out'), (Get-LauncherString 'ListPdf.Word.Line.AsIs'))
        if ($parts.Count -eq 1) {
            $fill += if ($Source -eq 'Rows') { @($Column | ForEach-Object { Get-LauncherString 'ListPdf.Word.Shown.Column' $_.Heading }) }
            else { Get-LauncherString 'ListPdf.Word.Part.Ask' }
        }
        else { $fill += Get-LauncherString 'ListPdf.Word.Line.Fill' }

        $default = if (-not $like -and $parts.Count -gt 1) { 2 } else { 0 }
        $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Line.Question' $there.Index) -Option $fill -Default $default

        $answered = $null
        if ($picked -eq 1) {
            $answered = [pscustomobject]@{ Index = $there.Index; AsIs = $true; Part = @() }
        }
        elseif ($picked -ge 2 -and $parts.Count -eq 1) {
            $part = if ($Source -eq 'Rows') { [pscustomobject]@{ Index = 1; Source = 'Column'; Column = $Column[$picked - 2].Name } }
            else { [pscustomobject]@{ Index = 1; Source = 'Ask'; Column = '' } }
            $answered = [pscustomobject]@{ Index = $there.Index; AsIs = $false; Part = @($part) }
        }
        elseif ($picked -ge 2) {
            $choices = @(for ($number = 1; $number -le $parts.Count; $number++) {
                    $option = @((Get-LauncherString 'ListPdf.Word.Part.Keep'), (Get-LauncherString 'ListPdf.Word.Part.Empty'))
                    $option += if ($Source -eq 'Rows') { @($Column | ForEach-Object { Get-LauncherString 'ListPdf.Word.Shown.Column' $_.Heading }) }
                    else { Get-LauncherString 'ListPdf.Word.Part.Ask' }

                    $at = 0
                    if ($like -and $like.Part.Count -ge $number) { $at = $like.Part[$number - 1] }
                    $chosen = Read-Choice -Default $at -Option $option `
                        -Question (Get-LauncherString 'ListPdf.Word.Part.Question' $number $parts.Count $parts[$number - 1])

                    $part = [pscustomobject]@{ Index = $number; Source = 'Keep'; Column = ''; Picked = $chosen }
                    if ($chosen -eq 1) { $part.Source = 'Empty' }
                    elseif ($chosen -ge 2 -and $Source -eq 'Rows') { $part.Source = 'Column'; $part.Column = $Column[$chosen - 2].Name }
                    elseif ($chosen -ge 2) { $part.Source = 'Ask' }
                    $part
                })
            $answered = [pscustomobject]@{ Index = $there.Index; AsIs = $false; Part = @($choices | Select-Object -Property Index, Source, Column) }
        }

        if ($answered -or -not $like) {
            $before["$($there.Style)|$($there.Text)"] = [pscustomobject]@{
                Part = @(if ($picked -ge 2 -and $parts.Count -gt 1) { $choices | ForEach-Object { $_.Picked } })
            }
        }
        if ($answered) { $answered }
    }
}

# A new repeated block of a section. Returns it, or nothing for no lines.
function Read-TemplateBlock {
    param(
        $Place,
        [object[]]$Column,

        [ValidateSet('Rows', 'Typed')]
        [string]$Source
    )

    $count = @($Place.Line).Count
    while ($true) {
        Write-Host ''
        $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Block.Lines')))".Trim()
        if (-not $answer) { return }

        $numbers = @(ConvertFrom-NumberList -Text $answer -Count $count)
        # One run of lines: a block is written where it stands.
        if ($numbers.Count -gt 0 -and $numbers[-1] - $numbers[0] -eq $numbers.Count - 1) { break }
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Block.Invalid' $count)) -ForegroundColor Yellow
    }

    $lines = @($Place.Line | Where-Object { $_.Index -in $numbers })
    $block = [pscustomobject]@{
        First = $numbers[0]; Last = $numbers[-1]; Source = $Source; SortBy = @(); LevelBy = ''; Level = @()
        Line = @(Read-BlockLine -Line $lines -Column $Column -Source $Source)
    }

    if ($Source -eq 'Rows') {
        $none = @(Get-LauncherString 'ListPdf.Word.Block.NoColumn') + @($Column.Heading)
        $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Block.LevelBy') -Option $none
        if ($picked -gt 0) { $block.LevelBy = $Column[$picked - 1].Name }

        while ($true) {
            Write-Host ''
            for ($i = 0; $i -lt $Column.Count; $i++) { Write-Host ('    {0,3}) {1}' -f ($i + 1), $Column[$i].Heading) }
            $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Block.SortBy')))".Trim()
            if (-not $answer) { break }

            # In the order typed, which is the order of importance.
            $typed = @($answer -split '[,;\s]+' | Where-Object { $_ })
            $wrong = @($typed | Where-Object { @(ConvertFrom-NumberList -Text $_ -Count $Column.Count).Count -ne 1 -or $_ -notmatch '^\d+$' })
            if ($wrong.Count -eq 0) {
                $block.SortBy = @($typed | ForEach-Object { $Column[[int]$_ - 1].Name })
                break
            }
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Choice.Invalid' $Column.Count)) -ForegroundColor Yellow
        }
    }

    return $block
}

# What repeats and what is asked for in one section. Changes the mapping.
function Edit-SectionChoice {
    param(
        $Mapping,
        $Place,
        [object[]]$Column
    )

    while ($true) {
        $section = @($Mapping.Section | Where-Object { $_.Name -eq $Place.Name }) | Select-Object -First 1

        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Section.Title' $Place.Name)) -ForegroundColor Cyan
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Lines.Legend')) -ForegroundColor DarkGray
        foreach ($line in $Place.Line) { Write-Host (Format-TemplateLine -Line $line) -ForegroundColor Gray }
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Section.Now' (Format-SectionChoice -Section $section -Place $Place)))

        $option = @(
            (Get-LauncherString 'ListPdf.Word.Section.Rows')
            (Get-LauncherString 'ListPdf.Word.Section.Typed')
            (Get-LauncherString 'ListPdf.Word.Section.Ask')
            (Get-LauncherString 'ListPdf.Word.Section.Clear')
            (Get-LauncherString 'ListPdf.Word.Section.Back'))
        $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Section.Question') -Option $option -Default 4
        if ($picked -eq 4) { return }

        if (-not $section) {
            $section = [pscustomobject]@{ Name = $Place.Name; Fingerprint = $Place.Fingerprint; Ask = @(); Block = @() }
        }

        if ($picked -eq 3) {
            $Mapping.Section = @($Mapping.Section | Where-Object { $_.Name -ne $Place.Name })
            continue
        }

        if ($picked -eq 2) {
            while ($true) {
                Write-Host ''
                $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Section.AskLines')))".Trim()
                $numbers = @(if ($answer) { ConvertFrom-NumberList -Text $answer -Count @($Place.Line).Count })
                if (-not $answer -or $numbers.Count -gt 0) { break }
                Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Block.Invalid' @($Place.Line).Count)) -ForegroundColor Yellow
            }
            # A line that repeats cannot be asked for as well.
            $repeated = @($section.Block | ForEach-Object { $_.First..$_.Last })
            if (@($numbers | Where-Object { $_ -in $repeated }).Count -gt 0) {
                Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Section.AskRepeated')) -ForegroundColor Yellow
            }
            $section.Ask = @($numbers | Where-Object { $_ -notin $repeated })
        }
        else {
            $block = Read-TemplateBlock -Place $Place -Column $Column -Source $(if ($picked -eq 0) { 'Rows' } else { 'Typed' })
            if (-not $block) { continue }
            # The new block takes the place of what it overlaps.
            $section.Block = @($section.Block | Where-Object { $_.Last -lt $block.First -or $_.First -gt $block.Last }) + $block
            $section.Ask = @($section.Ask | Where-Object { $_ -lt $block.First -or $_ -gt $block.Last })
        }

        $section.Fingerprint = $Place.Fingerprint
        $Mapping.Section = @($Mapping.Section | Where-Object { $_.Name -ne $Place.Name })
        if (@($section.Block).Count -gt 0 -or @($section.Ask).Count -gt 0) { $Mapping.Section = @($Mapping.Section) + $section }
    }
}

# Whether the mapping says where the rows of the list go.
function Test-ListPlaced {
    param(
        $Mapping
    )

    return [bool]($Mapping.ListAtEnd -or @($Mapping.Section | ForEach-Object { $_.Block } | Where-Object { $_.Source -eq 'Rows' }).Count -gt 0)
}

# The lines of a section that look like the pattern of one item, as first-last:
# a template shows such lines with the same heading more than once, from the
# first of them to the next heading of that level that stands alone. Nothing
# when no heading is repeated.
function Get-PatternRange {
    param(
        $Section
    )

    $lines = @($Section.Line)
    $headings = @($lines | Where-Object { $null -ne $_.Level })
    if ($headings.Count -eq 0) { $headings = @($lines | Where-Object { $_.Text.Trim() }) }
    $depth = {
        param($Line)
        if ($null -ne $Line.Level) { return $Line.Level }
        if ($null -ne $Line.ListLevel) { return $Line.ListLevel }
        return 1
    }

    $repeated = @($headings | Group-Object -Property Text | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Group })
    if ($repeated.Count -eq 0) {
        if ($lines.Count -eq 1) { return '1' }
        return ''
    }

    $numbers = @($repeated | ForEach-Object { $_.Index } | Sort-Object)
    $top = @($repeated | ForEach-Object { & $depth $_ } | Sort-Object)[0]
    $next = @($headings | Where-Object { $_.Index -gt $numbers[-1] -and (& $depth $_) -le $top }) | Select-Object -First 1
    $last = if ($next) { $next.Index - 1 } else { $lines[-1].Index }

    return "$($numbers[0])-$last"
}

# The heading lines of a block, the first of each level.
function Get-LevelHeading {
    param(
        [object[]]$Line
    )

    $by = 'Level'
    if (@($Line | Where-Object { $null -ne $_.Level }).Count -eq 0) { $by = 'ListLevel' }

    $seen = @{}
    foreach ($there in $Line) {
        $level = $there.$by
        if ($null -eq $level -or $seen.ContainsKey($level)) { continue }
        $seen[$level] = $true
        $there
    }
}

# Asks which paragraphs of a section show one item of the list: by their
# headings, numbered as Word shows them, or by paragraph where there are none.
# Returns their numbers, or nothing to go back.
function Read-PatternParagraph {
    param(
        $Section
    )

    $count = @($Section.Line).Count
    $headings = @(Get-SectionHeading -Line $Section.Line)
    $proposal = Get-PatternRange -Section $Section
    Write-Host ''

    if ($headings.Count -gt 1) {
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.List.Outline' $Section.Name)) -ForegroundColor Cyan
        $least = @($headings | ForEach-Object { $_.Depth } | Sort-Object)[0]
        foreach ($heading in $headings) {
            $indent = '  ' * ($heading.Depth - $least)
            Write-Host ('      {0}{1}  {2}' -f $indent, $heading.Shown, (Format-ShortText -Text $heading.Text))
        }

        # The proposal, in the numbers of the headings.
        $offered = ''
        if ($proposal) {
            $ends = @($proposal -split '-' | ForEach-Object { [int]$_ })
            $range = Get-HeadingRange -Heading $headings -First $ends[0] -Last $ends[-1] -Count $count
            if ($range) {
                $offered = $range.From.Key
                if ($range.To.Index -ne $range.From.Index) { $offered = "$($range.From.Key)-$($range.To.Key)" }
            }
        }

        while ($true) {
            Write-Host ''
            $prompt = if ($offered) { Get-LauncherString 'ListPdf.Word.List.Headings' $offered }
            else { Get-LauncherString 'ListPdf.Word.List.HeadingsNone' $headings[0].Key }
            $answer = "$(Read-Host ('  ' + $prompt))".Trim()
            if (-not $answer) { $answer = $offered }
            if (-not $answer) { return }

            $taken = ConvertFrom-HeadingRange -Text $answer -Heading $headings -Count $count
            if ($taken) { return ($taken.First..$taken.Last) }
            Clear-O365PendingInput
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.List.NoHeading' $answer)) -ForegroundColor Yellow
        }
    }

    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Lines.Legend')) -ForegroundColor DarkGray
    foreach ($line in $Section.Line) { Write-Host (Format-TemplateLine -Line $line) -ForegroundColor Gray }
    while ($true) {
        Write-Host ''
        $prompt = if ($proposal) { Get-LauncherString 'ListPdf.Word.List.Lines' $proposal }
        else { Get-LauncherString 'ListPdf.Word.List.LinesNone' }
        $answer = "$(Read-Host ('  ' + $prompt))".Trim()
        if (-not $answer) { $answer = $proposal }
        if (-not $answer) { return }

        $numbers = @(ConvertFrom-NumberList -Text $answer -Count $count)
        if ($numbers.Count -gt 0 -and $numbers[-1] - $numbers[0] -eq $numbers.Count - 1) { return $numbers }
        Clear-O365PendingInput
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Block.Invalid' $count)) -ForegroundColor Yellow
    }
}

# Asks where the rows of the list go, and then for each column where in them.
# Changes the mapping; every column ends up placed, below its item, or left out
# on purpose.
function Edit-ListPlacement {
    param(
        $Mapping,
        $Place,
        [object[]]$Column
    )

    $sections = @($Place.Section)
    $back = $false
    while ($true) {
        $option = @($sections | ForEach-Object { Format-SectionOffer -Section $_ })
        $option += Get-LauncherString 'ListPdf.Word.List.End'

        # The section with the most headings, or else one with repeated lines.
        $default = $sections.Count
        $most = 0
        for ($i = 0; $i -lt $sections.Count; $i++) {
            $score = 1 + 10 * @($sections[$i].Line | Where-Object { $null -ne $_.Level }).Count
            if (Get-PatternRange -Section $sections[$i]) { $score += 5 }
            if ($score -gt $most) { $most = $score; $default = $i }
        }

        # After going back, Enter takes the end of the document, which always works.
        if ($back) { $default = $sections.Count }
        $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.List.Question') -Option $option -Default $default
        if ($picked -eq $sections.Count) {
            $left = @(foreach ($there in $Column) {
                    $answer = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.List.Column' $there.Heading) -Option @(
                        (Get-LauncherString 'ListPdf.Word.List.AtEnd'), (Get-LauncherString 'ListPdf.Word.List.Out'))
                    if ($answer -eq 1) { $there.Name }
                })
            $Mapping.LeftOut = $left
            $Mapping.ListAtEnd = $true
            foreach ($section in $Mapping.Section) { $section.Block = @($section.Block | Where-Object { $_.Source -ne 'Rows' }) }
            $Mapping.Section = @($Mapping.Section | Where-Object { @($_.Block).Count -gt 0 -or @($_.Ask).Count -gt 0 })
            return
        }

        $section = $sections[$picked]
        $numbers = @(Read-PatternParagraph -Section $section)
        if ($numbers.Count -gt 0) { break }
        $back = $true
    }

    $lines = @($section.Line | Where-Object { $_.Index -in $numbers })

    $none = @(Get-LauncherString 'ListPdf.Word.Block.NoColumn') + @($Column.Heading)
    $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Block.LevelBy') -Option $none
    $levelBy = if ($picked -gt 0) { $Column[$picked - 1].Name } else { '' }

    $headings = @(Get-LevelHeading -Line $lines)

    # The places a column can take. Where the pattern has headings, they are the
    # lines of its first item, in their order, and the headings of the other
    # levels; the rest of the pattern only repeats what the first item shows.
    $offered = $lines
    if ($headings.Count -gt 0) {
        $by = if (@($lines | Where-Object { $null -ne $_.Level }).Count -gt 0) { 'Level' } else { 'ListLevel' }
        $next = @($lines | Where-Object { $null -ne $_.$by -and $_.Index -gt $headings[0].Index }) | Select-Object -First 1
        $end = if ($next) { $next.Index - 1 } else { $lines[-1].Index }
        $offered = @($lines | Where-Object { $_.Index -le $end }) +
        @($headings | Where-Object { $_.Index -gt $end })
    }

    # Each is named by the heading it is, or by its place under one.
    $named = @(Get-SectionHeading -Line $section.Line)
    $targets = [System.Collections.Generic.List[object]]::new()
    foreach ($line in $offered) {
        $parts = @($line.Part)
        if (-not $line.Text.Trim() -and $parts.Count -eq 1) { continue }
        $above = @($named | Where-Object { $_.Index -le $line.Index }) | Select-Object -Last 1

        for ($part = 1; $part -le $parts.Count; $part++) {
            $text = Format-ShortText -Text $parts[$part - 1] -Most 40
            $label = if ($above -and $above.Index -eq $line.Index -and $parts.Count -eq 1) {
                Get-LauncherString 'ListPdf.Word.List.Heading' $above.Shown $text
            }
            elseif ($above) {
                if ($parts.Count -eq 1) { Get-LauncherString 'ListPdf.Word.List.Under' $above.Shown ($line.Index - $above.Index) $line.Style $text }
                else { Get-LauncherString 'ListPdf.Word.List.UnderPart' $above.Shown ($line.Index - $above.Index) $line.Style $part $text }
            }
            elseif ($parts.Count -eq 1) { Get-LauncherString 'ListPdf.Word.List.Target' $line.Index $line.Style $text }
            else { Get-LauncherString 'ListPdf.Word.List.TargetPart' $line.Index $line.Style $part $text }
            $targets.Add([pscustomobject]@{ Line = $line.Index; Part = $part; Label = $label })
        }
    }

    # "line|part" to the column that takes it.
    $taken = @{}
    $left = [System.Collections.Generic.List[string]]::new()

    foreach ($there in $Column) {
        if ($there.Name -eq $levelBy) { continue }

        $free = @($targets | Where-Object { -not $taken.ContainsKey("$($_.Line)|$($_.Part)") })
        $option = @((Get-LauncherString 'ListPdf.Word.List.Below'), (Get-LauncherString 'ListPdf.Word.List.Out'))
        $option += @($free | ForEach-Object { $_.Label })

        # SharePoint's own title column is what a heading usually says.
        $default = 0
        if ($there.Name -in 'Title', 'LinkTitle' -and $headings.Count -gt 0) {
            for ($i = 0; $i -lt $free.Count; $i++) {
                if ($free[$i].Line -eq $headings[0].Index -and $free[$i].Part -eq 1) { $default = $i + 2 }
            }
        }

        $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.List.Column' $there.Heading) -Option $option -Default $default
        if ($picked -eq 1) { $left.Add($there.Name) }
        if ($picked -lt 2) { continue }

        $target = $free[$picked - 2]
        $taken["$($target.Line)|$($target.Part)"] = $there.Name

        # A column that is the heading of one level is that of the others too.
        if ($target.Part -eq 1 -and @($headings | Where-Object { $_.Index -eq $target.Line }).Count -gt 0) {
            foreach ($heading in $headings) {
                if (-not $taken.ContainsKey("$($heading.Index)|1")) { $taken["$($heading.Index)|1"] = $there.Name }
            }
        }
    }

    $mapped = @(foreach ($line in $lines) {
            $parts = @($line.Part)
            if (@(1..$parts.Count | Where-Object { $taken.ContainsKey("$($line.Index)|$_") }).Count -eq 0) { continue }
            [pscustomobject]@{
                Index = $line.Index
                AsIs  = $false
                # A part nothing was chosen for is left empty rather than
                # showing the template's stand-in on every item.
                Part  = @(foreach ($part in 1..$parts.Count) {
                        $name = $taken["$($line.Index)|$part"]
                        [pscustomobject]@{ Index = $part; Source = $(if ($name) { 'Column' } else { 'Empty' }); Column = "$name" }
                    })
            }
        })

    $block = [pscustomobject]@{
        First = $numbers[0]; Last = $numbers[-1]; Source = 'Rows'; SortBy = @(); LevelBy = $levelBy; Level = @(); Line = $mapped
    }
    $now = @($Mapping.Section | Where-Object { $_.Name -eq $section.Name }) | Select-Object -First 1
    if (-not $now) { $now = [pscustomobject]@{ Name = $section.Name; Fingerprint = $section.Fingerprint; Ask = @(); Block = @() } }
    $now.Fingerprint = $section.Fingerprint
    $now.Block = @($now.Block | Where-Object { $_.Last -lt $block.First -or $_.First -gt $block.Last }) + $block
    $now.Ask = @($now.Ask | Where-Object { $_ -lt $block.First -or $_ -gt $block.Last })

    $Mapping.Section = @($Mapping.Section | Where-Object { $_.Name -ne $section.Name }) + $now
    $Mapping.LeftOut = $left.ToArray()
    $Mapping.ListAtEnd = $false
}

# Where one column of the list ends up, in a few words.
function Format-ColumnChoice {
    param(
        $Mapping,
        [string]$Name,

        # The sections of the template.
        [object[]]$Section
    )

    $places = @(
        foreach ($field in ($Mapping.Field | Where-Object { $_.Source -eq 'Column' -and $_.Column -eq $Name })) {
            Get-LauncherString 'ListPdf.Word.Columns.Field' $field.Name
        }
        foreach ($chosen in $Mapping.Section) {
            $there = @($Section | Where-Object { $_.Name -eq $chosen.Name }) | Select-Object -First 1
            foreach ($block in ($chosen.Block | Where-Object { $_.Source -eq 'Rows' })) {
                $numbers = @($block.Line | Where-Object { @($_.Part | Where-Object { $_.Source -eq 'Column' -and $_.Column -eq $Name }).Count -gt 0 } |
                        ForEach-Object { $_.Index })
                if ($numbers.Count -gt 0) {
                    $names = @($numbers | ForEach-Object { Format-ParagraphName -Section $there -Index $_ }) -join ', '
                    Get-LauncherString 'ListPdf.Word.Columns.Line' $chosen.Name $names
                }
                if ($block.LevelBy -eq $Name) { Get-LauncherString 'ListPdf.Word.Columns.Number' }
            }
        })

    if ($places.Count -gt 0) { return ($places -join '; ') }
    if ($Name -in $Mapping.LeftOut) { return Get-LauncherString 'ListPdf.Word.Columns.Out' }
    if (@($Mapping.Section | ForEach-Object { $_.Block } | Where-Object { $_.Source -eq 'Rows' }).Count -gt 0) {
        return Get-LauncherString 'ListPdf.Word.Columns.Below'
    }
    return Get-LauncherString 'ListPdf.Word.Columns.End'
}

# The overview of the places, until Enter. Changes the mapping.
function Edit-ToolMapping {
    param(
        $Mapping,
        $Place,
        [object[]]$Column
    )

    $fields = @($Place.Field)
    $sections = @($Place.Section)
    $total = $fields.Count + $sections.Count

    while ($true) {
        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Map.Title')) -ForegroundColor Cyan
        for ($i = 0; $i -lt $fields.Count; $i++) {
            $now = @($Mapping.Field | Where-Object { $_.Name -eq $fields[$i].Name }) | Select-Object -First 1
            Write-Host ('    {0,3}) {1}: {2}' -f ($i + 1), (Get-LauncherString 'ListPdf.Word.Map.Field' $fields[$i].Name), (Format-FieldChoice -Field $now -Column $Column))
        }
        for ($i = 0; $i -lt $sections.Count; $i++) {
            $now = @($Mapping.Section | Where-Object { $_.Name -eq $sections[$i].Name }) | Select-Object -First 1
            Write-Host ('    {0,3}) {1}: {2}' -f ($fields.Count + $i + 1), (Get-LauncherString 'ListPdf.Word.Map.Section' $sections[$i].Name @($sections[$i].Line).Count), (Format-SectionChoice -Section $now -Place $sections[$i]))
        }
        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Columns.Title')) -ForegroundColor Cyan
        foreach ($there in $Column) {
            Write-Host ('      ' + (Get-LauncherString 'ListPdf.Word.Columns.At' $there.Heading (Format-ColumnChoice -Mapping $Mapping -Name $there.Name -Section $sections)))
        }
        Write-Host ''
        Write-Host ('      l) ' + (Get-LauncherString 'ListPdf.Word.Map.List'))
        Write-Host ('      d) ' + (Get-LauncherString 'ListPdf.Word.Map.Date' $Mapping.DateFormat))
        Write-Host ('      f) ' + (Get-LauncherString 'ListPdf.Word.Map.FileName' $Mapping.FileName))

        Write-Host ''
        $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Map.Prompt' $total)))".Trim()
        if (-not $answer) { return }

        if ($answer -eq 'l') {
            Edit-ListPlacement -Mapping $Mapping -Place $Place -Column $Column
            continue
        }
        if ($answer -eq 'd') {
            $typed = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Map.Date.Prompt')))".Trim()
            if ($typed) {
                try { $null = (Get-Date).ToString($typed); $Mapping.DateFormat = $typed }
                catch { Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Yellow }
            }
            continue
        }
        if ($answer -eq 'f') {
            $typed = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Map.FileName.Prompt')))".Trim()
            if ($typed) { $Mapping.FileName = $typed }
            continue
        }

        $number = 0
        if (-not [int]::TryParse($answer, [ref]$number) -or $number -lt 1 -or $number -gt $total) {
            Clear-O365PendingInput
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Choice.Invalid' $total)) -ForegroundColor Yellow
            continue
        }
        if ($number -le $fields.Count) { Edit-FieldChoice -Mapping $Mapping -Place $fields[$number - 1] -Column $Column }
        else { Edit-SectionChoice -Mapping $Mapping -Place $sections[$number - $fields.Count - 1] -Column $Column }
    }
}

# The choices for this run: the saved ones, changed or new ones. Nothing when a
# run that may not ask has none that fit.
function Get-ToolMapping {
    param(
        [Parameter(Mandatory)]
        [string]$Path,

        $Place,
        [object[]]$Column
    )

    $mapping = $null
    $change = $true
    if (Test-Path -LiteralPath $Path) {
        try { $mapping = Read-SpoTemplateMapping -Path $Path }
        catch { Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Yellow }
    }

    if ($mapping) {
        $problems = @(Test-SpoTemplateMapping -Mapping $mapping -Place $Place -Column $Column | Where-Object { $_.Severity -eq 'Error' })
        if ($problems.Count -eq 0) {
            if ($NoPrompt) { return $mapping }
            Write-Host ''
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Saved.Found' $Path)) -ForegroundColor Gray
            # Choices that give the list no place are not offered as they are.
            if (Test-ListPlaced -Mapping $mapping) {
                $change = Read-YesNo -Question (Get-LauncherString 'ListPdf.Word.Saved.Change')
                if (-not $change) { return $mapping }
            }
        }
        else {
            Write-Host ''
            foreach ($problem in $problems) { Write-Host ('  ' + $problem.Message) -ForegroundColor Yellow }
            # What no longer fits is set up again; the rest is kept.
            $fieldGone = @($problems | Where-Object { $_.Kind -eq 'Field' } | ForEach-Object { $_.Name })
            $sectionGone = @($problems | Where-Object { $_.Kind -eq 'Section' } | ForEach-Object { $_.Name })
            $mapping.Field = @($mapping.Field | Where-Object { $_.Name -notin $fieldGone })
            $mapping.Section = @($mapping.Section | Where-Object { $_.Name -notin $sectionGone })
            if ($NoPrompt) { return }
        }
    }
    else {
        if ($NoPrompt) { return }
        $mapping = Get-SpoTemplateSuggestion -Place $Place -Column $Column
    }

    # The list comes first: without a place for its rows there is little else to
    # decide.
    if (-not (Test-ListPlaced -Mapping $mapping)) {
        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.List.Unplaced')) -ForegroundColor Yellow
        Edit-ListPlacement -Mapping $mapping -Place $Place -Column $Column
    }
    Edit-ToolMapping -Mapping $mapping -Place $Place -Column $Column
    $null = Export-SpoTemplateMapping -Mapping $mapping -Path $Path
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Saved.Written' $Path)) -ForegroundColor Gray

    return $mapping
}

# One question of the draft. Returns what was typed; empty keeps what is shown.
function Read-TemplateAnswer {
    param(
        $Question,
        [string]$Proposal
    )

    # What the list proposes, or else the template's own text.
    $shown = if ($Proposal) { $Proposal } else { $Question.Default }

    if (-not $Question.MultiLine) {
        return "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Question.Line' $Question.Label ($shown -replace '\r?\n', ' / '))))".Trim()
    }

    Write-Host ''
    Write-Host "  $($Question.Label)" -ForegroundColor Cyan
    foreach ($line in ("$shown" -split "`r?`n")) { Write-Host "    [$line]" -ForegroundColor Gray }
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Question.Lines')) -ForegroundColor Gray

    $lines = [System.Collections.Generic.List[string]]::new()
    while ($true) {
        $line = "$(Read-Host '  >')".TrimEnd()
        if (-not $line) { break }
        $lines.Add($line)
    }

    return ($lines -join "`n")
}

# The entries of one typed block, until the first part of one is left empty.
function Read-TemplateEntry {
    param(
        $Block
    )

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Entry.Title' $Block.Section $Block.First)) -ForegroundColor Cyan
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Entry.Help')) -ForegroundColor Gray

    $number = 0
    while ($true) {
        $number++
        $entry = @{}
        foreach ($part in $Block.Part) {
            $sample = $part.Default -replace '\r?\n', ' / '
            $typed = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Entry.Part' $number $sample)))".Trim()
            if (-not $typed -and $entry.Count -eq 0) { return }
            $entry[$part.Key] = $typed
        }
        $entry
    }
}

# The whole run, from the template to the opened folder. Returns the exit code.
function Invoke-TemplateExport {
    param(
        [Parameter(Mandatory)]
        [string]$List,

        # The chosen view; none: the whole list.
        $View,

        [string]$TemplateUrl,

        [string]$MappingPath,

        [Parameter(Mandatory)]
        [string]$OutputFolder
    )

    if ($TemplateUrl) {
        $template = Save-SpoTemplate -Address $TemplateUrl
    }
    elseif ($NoPrompt) {
        Write-Problem -Title (Get-LauncherString 'ListPdf.Word.Template.Needed')
        return 2
    }
    else {
        $template = Read-Template
        if (-not $template) {
            Write-Problem -Title (Get-LauncherString 'ListPdf.Word.Template.Cancelled')
            return 1
        }
    }

    $place = Get-SpoTemplatePlace -Path $template
    if (@($place.Field).Count + @($place.Section).Count -eq 0) {
        Write-Problem -Title (Get-LauncherString 'ListPdf.Word.Unmarked.Title') -Detail @((Get-LauncherString 'ListPdf.Word.Unmarked.Hint'))
        return 1
    }

    $of = @{ Library = $List }
    $name = $List
    if ($View) {
        $of['View'] = $View.Id.ToString()
        $name = "$List $($View.Title)"
    }
    $columns = @(Get-SpoViewColumn @of)

    if (-not $MappingPath) { $MappingPath = Get-MappingPath -TemplatePath $template -List $List }
    $mapping = Get-ToolMapping -Path $MappingPath -Place $place -Column $columns
    if (-not $mapping) {
        Write-Problem -Title (Get-LauncherString 'ListPdf.Word.Mapping.Needed' $MappingPath)
        return 2
    }

    $draft = Get-SpoTemplateDraft @of -TemplatePath $template -Mapping $mapping

    if ($draft.RowCount -eq 0) {
        Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Empty.Title' $name) -Detail @((Get-LauncherString 'ListPdf.Run.Empty.Hint'))
        return 1
    }

    $answers = @{}
    $entries = @{}
    if (-not $NoPrompt) {
        $questions = @($draft.Question)
        if ($questions.Count -gt 0) {
            Write-Host ''
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Question.Intro')) -ForegroundColor Cyan
        }
        # The title of one item may be wanted in two places; it is asked once.
        $titles = @{}
        foreach ($question in $questions) {
            $item = if ($question.Id -like 'Parent|*') { ($question.Id -split '\|')[-1] } else { '' }

            if ($item -and $titles.ContainsKey($item)) { $answer = $titles[$item] }
            else { $answer = Read-TemplateAnswer -Question $question -Proposal $question.Value }

            if ($item) { $titles[$item] = $answer }
            if ($answer) { $answers[$question.Id] = $answer }
        }

        foreach ($block in $draft.Entry) {
            $entries[$block.Id] = @(Read-TemplateEntry -Block $block)
        }
    }

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Writing' $name)) -ForegroundColor Cyan

    $export = Export-SpoTemplateDocument -Draft $draft -Answer $answers -Entry $entries -Folder $OutputFolder

    # What the draft already said is not said again.
    foreach ($warning in ($export.Warning | Where-Object { $_ -notin $draft.Warning })) {
        Write-Host "  $warning" -ForegroundColor Yellow
    }

    $errors = @($export.Finding | Where-Object { $_.Severity -eq 'Error' })
    if ($errors.Count -gt 0) {
        # With the start of the value, so it can be looked up in the list.
        $lines = @($errors | Select-Object -First 8 | ForEach-Object {
                $about = ''
                $detail = $_.PSObject.Properties['Detail']
                if ($detail -and $detail.Value -and $detail.Value.PSObject.Properties['Value']) {
                    $value = "$($detail.Value.Value)"
                    if ($value.Length -gt 60) { $value = $value.Substring(0, 60) + '...' }
                    $about = "  [$value]"
                }
                "$($_.Message)$about"
            })
        if ($errors.Count -gt 8) { $lines += (Get-LauncherString 'ListPdf.Run.Unverified.More' ($errors.Count - 8)) }
        $lines += ''
        $lines += (Get-LauncherString 'ListPdf.Run.Unverified.File' $export.Path)
        Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Unverified.Title' $errors.Count) -Detail $lines
        return 1
    }

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Done' $export.RowCount $export.PageCount)) -ForegroundColor Green
    Write-Host ('  ' + $export.Path) -ForegroundColor Green
    if (-not $export.Verified) {
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.NotFullyVerified')) -ForegroundColor Yellow
    }

    return (Complete-ToolExport -Path $export.Path)
}
