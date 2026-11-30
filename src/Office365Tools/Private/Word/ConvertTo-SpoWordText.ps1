<#
.SYNOPSIS
    Internal: turns a cell value into the paragraphs of a Word document.
.DESCRIPTION
    Plain text becomes one paragraph per line. Rich text keeps its paragraphs,
    bullets and numbers, and what is bold, italic or underlined; a link stays as
    its text and a picture as its description. Scripts, styles and the pictures
    themselves are left out, so nothing in a list can make Word fetch or run
    anything.
.PARAMETER Value
    The value as read from the list.
.PARAMETER Html
    The value is rich text.
.OUTPUTS
    One object per paragraph, with Piece: Text, Bold, Italic and Underline.
.EXAMPLE
    ConvertTo-SpoWordText -Value '<p><b>Yes</b></p>' -Html
#>
function ConvertTo-SpoWordText {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        $Value,

        [Parameter()]
        [switch]$Html
    )

    $piece = {
        param([string]$Text, $Format)
        [pscustomobject]@{
            Text      = $Text
            Bold      = [bool]($Format -and $Format.Bold)
            Italic    = [bool]($Format -and $Format.Italic)
            Underline = [bool]($Format -and $Format.Underline)
        }
    }

    if (-not $Html) {
        foreach ($line in ("$(ConvertTo-SpoCellText -Value $Value)" -split "`r?`n")) {
            if ($line.Trim()) { [pscustomobject]@{ Piece = @(& $piece $line.Trim() $null) } }
        }
        return
    }

    $source = [string]$Value
    $source = [regex]::Replace($source, '(?is)<!--.*?-->', '')
    $source = [regex]::Replace($source, '(?is)<(script|style)\b[^>]*>.*?</\1\s*>', '')
    $source = [regex]::Replace($source, '(?is)<(script|style)\b[^>]*>.*', '')

    $open = [System.Collections.Generic.List[object]]::new()
    $lists = [System.Collections.Generic.List[object]]::new()
    $current = [System.Collections.Generic.List[object]]::new()

    # Ends the paragraph being built, if it says anything.
    $finish = {
        if (((@($current | ForEach-Object { $_.Text }) -join '').Trim())) {
            $current[0].Text = $current[0].Text.TrimStart(' ', "`n")
            $current[$current.Count - 1].Text = $current[$current.Count - 1].Text.TrimEnd(' ', "`n")
            [pscustomobject]@{ Piece = $current.ToArray() }
        }
        $current.Clear()
    }

    $blockTags = 'p', 'div', 'li', 'ul', 'ol', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'tr', 'table', 'blockquote'

    foreach ($token in [regex]::Split($source, '(<[^>]*>)')) {
        if (-not $token) { continue }

        $tag = [regex]::Match($token, '^<\s*(?<close>/?)\s*(?<name>[a-zA-Z][a-zA-Z0-9:-]*)(?<rest>[^>]*?)(?<self>/?)\s*>$')
        if ($token.StartsWith('<') -and $tag.Success) {
            $name = $tag.Groups['name'].Value.ToLowerInvariant()

            if ($tag.Groups['close'].Value) {
                if ($name -in $blockTags) { & $finish }
                if ($name -in 'ul', 'ol' -and $lists.Count -gt 0) { $lists.RemoveAt($lists.Count - 1) }
                for ($at = $open.Count - 1; $at -ge 0; $at--) {
                    if ($open[$at].Name -eq $name) { $open.RemoveRange($at, $open.Count - $at); break }
                }
                continue
            }

            if ($name -in $blockTags) { & $finish }
            $format = if ($open.Count -gt 0) { $open[$open.Count - 1] } else { $null }

            if ($name -eq 'br') {
                if ($current.Count -gt 0) { $current.Add((& $piece "`n" $format)) }
            }
            elseif ($name -in 'ul', 'ol') {
                $lists.Add([pscustomobject]@{ Ordered = $name -eq 'ol'; Count = 0 })
            }
            elseif ($name -eq 'li' -and $lists.Count -gt 0) {
                $list = $lists[$lists.Count - 1]
                $list.Count++
                $mark = if ($list.Ordered) { "$($list.Count). " } else { "$([char]0x2022) " }
                $current.Add((& $piece (('    ' * ($lists.Count - 1)) + $mark) $null))
            }
            elseif ($name -eq 'img') {
                $alt = [regex]::Match($tag.Groups['rest'].Value, '(?i)(?:^|\s)alt\s*=\s*(["''])(?<text>.*?)\1').Groups['text'].Value
                if ($alt) { $current.Add((& $piece ([System.Net.WebUtility]::HtmlDecode($alt)) $format)) }
            }
            elseif ($name -in 'td', 'th' -and $current.Count -gt 0) {
                $current.Add((& $piece ' ' $format))
            }

            if ($name -notin 'br', 'img', 'hr', 'meta', 'input', 'link' -and -not $tag.Groups['self'].Value) {
                $style = [regex]::Match($tag.Groups['rest'].Value, '(?i)\bstyle\s*=\s*(["''])(?<css>.*?)\1').Groups['css'].Value
                $open.Add([pscustomobject]@{
                        Name      = $name
                        Bold      = [bool](($format -and $format.Bold) -or $name -in 'b', 'strong' -or $style -match '(?i)font-weight\s*:\s*(bold|[6-9]00)')
                        Italic    = [bool](($format -and $format.Italic) -or $name -in 'i', 'em' -or $style -match '(?i)font-style\s*:\s*italic')
                        Underline = [bool](($format -and $format.Underline) -or $name -eq 'u' -or $style -match '(?i)text-decoration(-line)?\s*:[^;]*underline')
                    })
            }
            continue
        }

        $text = [System.Net.WebUtility]::HtmlDecode($token)
        $text = [regex]::Replace($text, "[$([char]0x200B)$([char]0x200C)$([char]0x200D)$([char]0xFEFF)]", '')
        $text = [regex]::Replace($text, '\s+', ' ')
        if (-not $text -or ($text -eq ' ' -and $current.Count -eq 0)) { continue }

        $format = if ($open.Count -gt 0) { $open[$open.Count - 1] } else { $null }
        $current.Add((& $piece $text $format))
    }

    & $finish
}
