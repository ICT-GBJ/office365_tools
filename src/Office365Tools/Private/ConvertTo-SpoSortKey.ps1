<#
.SYNOPSIS
    Internal: turns a cell value into what it is sorted by.
.DESCRIPTION
    Numbers and dates sort as what they are. Text sorts with the numbers
    inside it compared as numbers, so 2 comes before 10, 4.2 before 4.10 and
    22/5 before 22/49. The different apostrophes people type are treated as one.

    A number column cannot tell 4.1 from 4.10: SharePoint stores both as the
    same number.
.PARAMETER Value
    The value as read from the list.
.OUTPUTS
    A number or a string, or $null when there is nothing to sort by.
.EXAMPLE
    ConvertTo-SpoSortKey -Value "'22/49"
#>
function ConvertTo-SpoSortKey {
    [CmdletBinding()]
    [OutputType([double], [string])]
    param(
        [Parameter(Position = 0)]
        [AllowNull()]
        $Value
    )

    if ($null -eq $Value) { return $null }

    if ($Value -is [datetime]) {
        return $Value.ToString('yyyyMMddHHmmssfffffff', [cultureinfo]::InvariantCulture)
    }

    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal] -or $Value -is [single]) {
        return [double]$Value
    }

    $text = ((ConvertTo-SpoCellText -Value $Value) -replace "[\u2018\u2019\u00B4\u0060]", "'").Trim()
    if (-not $text) { return $null }

    # Every run of digits padded to one width, which is what makes a plain
    # comparison of text compare the numbers in it as numbers.
    return [regex]::Replace($text, '\d+', [System.Text.RegularExpressions.MatchEvaluator] {
            param($digits)
            $digits.Value.PadLeft(30, '0')
        })
}
