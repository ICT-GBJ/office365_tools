<#
.SYNOPSIS
    Internal: the item a numbered sub-item belongs to.
.DESCRIPTION
    4.1, 4.2 and 4.3 belong to item 4. This is the first part of such a number,
    which is what rows are grouped by, so every output format groups the same
    way. A value that does not start with a number is its own group.
.PARAMETER Value
    The value as read from the list.
.OUTPUTS
    The group as text; empty when there is nothing in the value.
.EXAMPLE
    Get-SpoNumberGroup -Value '4.2'
    Returns 4.
#>
function Get-SpoNumberGroup {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        $Value
    )

    $text = "$(ConvertTo-SpoCellText -Value $Value)".Trim()

    # An apostrophe typed before a number is how some people stop it being read
    # as one.
    $match = [regex]::Match($text, '^[^\w]{0,2}(?<first>\d+)(?!\w)')
    if ($match.Success) { return ($match.Groups['first'].Value.TrimStart('0') -replace '^$', '0') }

    return $text
}
