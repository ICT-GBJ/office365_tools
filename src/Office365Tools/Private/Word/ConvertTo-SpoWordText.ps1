<#
.SYNOPSIS
    Internal: turns a cell value into the paragraphs of a Word document.
.DESCRIPTION
    Plain text becomes one paragraph per line. Rich text keeps its paragraphs,
    bullets and numbers, and what is bold, italic or underlined; a picture stays
    as its description. A link, in rich text or as the value of a Hyperlink
    column, keeps its address in Link, if that is a http, https, mailto or tel
    address: the document turns it into a link that can be clicked. Scripts,
    styles and the pictures themselves are left out, so nothing in a list can
    make Word fetch or run anything.
.PARAMETER Value
    The value as read from the list.
.PARAMETER Html
    The value is rich text.
.PARAMETER SiteUrl
    Address of the site, for resolving relative links. Without it a relative
    link stays text.
.OUTPUTS
    One object per paragraph, with Piece: Text, Bold, Italic, Underline and Link.
.EXAMPLE
    ConvertTo-SpoWordText -Value '<p><b>Yes</b></p>' -Html
#>
function ConvertTo-SpoWordText {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSReviewUnusedParameter', 'SiteUrl',
        Justification = 'Used inside the script block that resolves a link, which the analyzer does not trace.')]
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        $Value,

        [Parameter()]
        [switch]$Html,

        [Parameter()]
        [string]$SiteUrl
    )

    $piece = {
        param([string]$Text, $Format)
        [pscustomobject]@{
            Text      = $Text
            Bold      = [bool]($Format -and $Format.Bold)
            Italic    = [bool]($Format -and $Format.Italic)
            Underline = [bool]($Format -and $Format.Underline)
            Link      = $(if ($Format) { [string]$Format.Link } else { '' })
        }
    }

    if (-not $Html) {
        $link = Get-SpoWordLinkValue -Value $Value
        if ($link) {
            [pscustomobject]@{ Piece = @(& $piece $link.Text ([pscustomobject]@{ Bold = $false; Italic = $false; Underline = $false; Link = $link.Url })) }
            return
        }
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

    # An address that may be a link: http, https, mailto or tel, whole or resolved
    # against the site's. Else nothing, and the text stays text.
    $address = {
        param([string]$Attributes)

        $found = [regex]::Match($Attributes, '(?:^|\s)href\s*=\s*(?:"(?<v>[^"]*)"|''(?<v>[^'']*)''|(?<v>[^\s>]+))', 'IgnoreCase')
        $candidate = if ($found.Success) { [System.Net.WebUtility]::HtmlDecode($found.Groups['v'].Value).Trim() } else { '' }
        if (-not $candidate -or $candidate.StartsWith('#')) { return '' }

        if ($candidate -notmatch '^[A-Za-z][A-Za-z0-9+.\-]*:') {
            if (-not $SiteUrl) { return '' }
            try { $candidate = [uri]::new([uri]($SiteUrl.TrimEnd('/') + '/'), $candidate).AbsoluteUri }
            catch { return '' }
        }

        return (Get-SpoSafeUrl -Url $candidate)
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
                        Link      = $(if ($name -eq 'a') { & $address $tag.Groups['rest'].Value } elseif ($format) { [string]$format.Link } else { '' })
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
# The address and the text of a Hyperlink column's value, or nothing for any
# other value or an address that is not http, https, mailto or tel.
function Get-SpoWordLinkValue {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        $Value
    )

    if ($null -eq $Value -or $Value -is [string] -or $Value -is [System.Collections.IEnumerable]) { return }

    $url = $Value.PSObject.Properties['Url']
    $description = $Value.PSObject.Properties['Description']
    if ($null -eq $url -or $null -eq $description) { return }

    $safe = Get-SpoSafeUrl -Url "$($url.Value)"
    if (-not $safe) { return }

    $said = "$($description.Value)".Trim()
    [pscustomobject]@{ Url = $safe; Text = $(if ($said) { $said } else { $safe }) }
}

# The pieces of several paragraphs as one run of pieces, a line break between
# the paragraphs, for a value that stands inside a line.
function ConvertTo-SpoWordInlinePiece {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)]
        [AllowEmptyCollection()]
        [object[]]$Paragraph
    )

    $first = $true
    foreach ($one in $Paragraph) {
        if (-not $first) { [pscustomobject]@{ Text = "`n"; Bold = $false; Italic = $false; Underline = $false; Link = '' } }
        $first = $false
        $one.Piece
    }
}
