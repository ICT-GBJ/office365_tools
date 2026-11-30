<#
    Internal: the numbers Word draws in front of the paragraphs of a template,
    such as "4." and "4.1". A .dotx does not hold them: Word counts them when it
    shows the file, so they are counted here the same way, to name a heading the
    way a person sees it.
#>

# A counter written in the format of its level.
function ConvertTo-SpoWordNumberText {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [int]$Number,

        [Parameter()]
        [string]$Format
    )

    if ($Format -in 'lowerLetter', 'upperLetter' -and $Number -gt 0) {
        # Word goes on after z with aa, bb and so on.
        $letter = [string][char](([int][char]'a') + (($Number - 1) % 26))
        $text = $letter * ([math]::Floor(($Number - 1) / 26) + 1)
        if ($Format -eq 'upperLetter') { return $text.ToUpperInvariant() }
        return $text
    }

    if ($Format -in 'lowerRoman', 'upperRoman' -and $Number -gt 0) {
        $rest = $Number
        $text = ''
        foreach ($pair in @(@(1000, 'm'), @(900, 'cm'), @(500, 'd'), @(400, 'cd'), @(100, 'c'), @(90, 'xc'), @(50, 'l'), @(40, 'xl'),
                @(10, 'x'), @(9, 'ix'), @(5, 'v'), @(4, 'iv'), @(1, 'i'))) {
            while ($rest -ge $pair[0]) {
                $text += $pair[1]
                $rest -= $pair[0]
            }
        }
        if ($Format -eq 'upperRoman') { return $text.ToUpperInvariant() }
        return $text
    }

    if ($Format -eq 'decimalZero' -and $Number -lt 10) { return "0$Number" }

    return "$Number"
}

# The label of every numbered paragraph of the body, by the paragraph.
function Get-SpoWordListLabel {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        [System.Xml.XmlDocument]$Document,

        [Parameter()]
        [AllowNull()]
        [System.Xml.XmlDocument]$Numbering,

        [Parameter(Mandatory)]
        [hashtable]$Style
    )

    $labels = @{}
    if (-not $Numbering) { return $labels }

    $of = Get-SpoWordNamespace -Document $Numbering
    $value = {
        param($Node, [string]$XPath)
        $found = $Node.SelectSingleNode($XPath, $of)
        if ($found) { $found.GetAttribute('val', $script:SpoWordNamespace) }
    }
    $attribute = { param($Node, [string]$Name) $Node.GetAttribute($Name, $script:SpoWordNamespace) }

    $lists = @{}
    $linked = @{}
    foreach ($abstract in $Numbering.SelectNodes('//w:abstractNum', $of)) {
        $levels = @{}
        foreach ($level in $abstract.SelectNodes('w:lvl', $of)) {
            $start = & $value $level 'w:start'
            $levels[[int](& $attribute $level 'ilvl')] = @{
                Start  = $(if ($start) { [int]$start } else { 1 })
                Format = & $value $level 'w:numFmt'
                Text   = & $value $level 'w:lvlText'
                Style  = & $value $level 'w:pStyle'
                Legal  = [bool]$level.SelectSingleNode('w:isLgl', $of)
            }
        }
        $id = & $attribute $abstract 'abstractNumId'
        $lists[$id] = @{ Level = $levels; Of = & $value $abstract 'w:numStyleLink' }
        $name = & $value $abstract 'w:styleLink'
        if ($name) { $linked[$name] = $id }
    }

    $numbers = @{}
    foreach ($number in $Numbering.SelectNodes('//w:num', $of)) {
        $override = @{}
        foreach ($change in $number.SelectNodes('w:lvlOverride', $of)) {
            $start = & $value $change 'w:startOverride'
            if ($start) { $override[[int](& $attribute $change 'ilvl')] = [int]$start }
        }
        $numbers[(& $attribute $number 'numId')] = @{ Abstract = & $value $number 'w:abstractNumId'; Override = $override }
    }

    $ns = Get-SpoWordNamespace -Document $Document
    $counters = @{}
    $restarted = @{}
    foreach ($paragraph in $Document.SelectNodes('//w:body//w:p', $ns)) {
        $styleId = Get-SpoWordStyle -Paragraph $paragraph
        $from = if ($styleId -and $Style.ContainsKey($styleId)) { $Style[$styleId] }
        $own = {
            param([string]$XPath)
            $found = $paragraph.SelectSingleNode($XPath, $ns)
            if ($found) { $found.GetAttribute('val', $script:SpoWordNamespace) }
        }

        $numId = & $own 'w:pPr/w:numPr/w:numId'
        if (-not $numId -and $from) { $numId = $from.Number }
        if (-not $numId -or -not $numbers.ContainsKey($numId)) { continue }

        $id = $numbers[$numId].Abstract
        # A list defined by a list style takes its levels from there.
        if ($lists.ContainsKey($id) -and $lists[$id].Of -and $linked.ContainsKey($lists[$id].Of)) { $id = $linked[$lists[$id].Of] }
        if (-not $lists.ContainsKey($id)) { continue }
        $levels = $lists[$id].Level

        $depth = & $own 'w:pPr/w:numPr/w:ilvl'
        if (-not $depth -and $from) { $depth = $from.Indent }
        if (-not $depth) {
            $depth = $levels.Keys | Where-Object { $styleId -and $levels[$_].Style -eq $styleId } | Sort-Object | Select-Object -First 1
        }
        $depth = [int]$depth
        if (-not $levels.ContainsKey($depth)) { continue }

        if (-not $counters.ContainsKey($id)) { $counters[$id] = @{} }
        $count = $counters[$id]
        if ($numbers[$numId].Override.ContainsKey($depth) -and -not $restarted.ContainsKey("$numId|$depth")) {
            $restarted["$numId|$depth"] = $true
            $count[$depth] = $numbers[$numId].Override[$depth]
        }
        elseif ($count.ContainsKey($depth)) { $count[$depth]++ }
        else { $count[$depth] = $levels[$depth].Start }

        foreach ($deeper in @($count.Keys | Where-Object { $_ -gt $depth })) { $count.Remove($deeper) }
        foreach ($higher in @($levels.Keys | Where-Object { $_ -lt $depth })) {
            if (-not $count.ContainsKey($higher)) { $count[$higher] = $levels[$higher].Start }
        }

        $level = $levels[$depth]
        $text = "$($level.Text)"
        if ($level.Format -eq 'bullet') {
            # A symbol of a picture font shows as an empty box elsewhere.
            if ($text -match '[\uE000-\uF8FF]') { $text = [string][char]0x2022 }
        }
        elseif ($level.Format -ne 'none') {
            for ($at = 8; $at -ge 0; $at--) {
                if (-not $text.Contains("%$($at + 1)")) { continue }
                $format = if ($level.Legal -or -not $levels.ContainsKey($at)) { 'decimal' } else { $levels[$at].Format }
                $number = if ($count.ContainsKey($at)) { $count[$at] } else { 1 }
                $text = $text.Replace("%$($at + 1)", (ConvertTo-SpoWordNumberText -Number $number -Format $format))
            }
        }
        $labels[$paragraph] = $text
    }

    return $labels
}
