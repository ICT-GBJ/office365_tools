<#
.SYNOPSIS
    Internal: sorts rows by one or more columns, the numbers in text as numbers.
.DESCRIPTION
    The ordering step between reading a list and turning it into a document, so
    every output format orders the same way.

    The first column decides, then the next. Rows with nothing in a column come
    after the others, in both directions. Rows that are equal keep the order
    they came in, which is the view's.
.PARAMETER Row
    The rows.
.PARAMETER By
    Property names, the most important first.
.PARAMETER Descending
    Reverse the order. Rows with nothing in a column still come last.
.OUTPUTS
    The rows in order.
.EXAMPLE
    Get-SpoSortedRow -Row $rows -By ChapterNo, Section
#>
function Get-SpoSortedRow {
    [CmdletBinding()]
    [OutputType([object])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [AllowEmptyCollection()]
        [object[]]$Row,

        [Parameter(Mandatory, Position = 1)]
        [ValidateNotNullOrEmpty()]
        [string[]]$By,

        [Parameter()]
        [switch]$Descending
    )

    $keyed = foreach ($record in $Row) {
        $entry = [ordered]@{ Row = $record }
        for ($level = 0; $level -lt $By.Count; $level++) {
            $property = $record.PSObject.Properties[$By[$level]]
            $value = $null
            if ($null -ne $property) { $value = $property.Value }

            $key = ConvertTo-SpoSortKey -Value $value
            $entry["Blank$level"] = [int]($null -eq $key)
            $entry["Key$level"] = $key
        }
        [pscustomobject]$entry
    }

    $order = for ($level = 0; $level -lt $By.Count; $level++) {
        @{ Expression = "Blank$level" }
        @{ Expression = "Key$level"; Descending = [bool]$Descending }
    }

    $keyed | Sort-Object -Property $order -Stable | ForEach-Object { $_.Row }
}
