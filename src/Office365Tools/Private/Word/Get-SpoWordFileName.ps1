<#
.SYNOPSIS
    Internal: the name of a document, from the mapping's pattern.
.DESCRIPTION
    {template} is the template's name, {today} and {today:format} are today, and
    {name of a field} is what that field says, its first line. What a file name
    cannot hold becomes a hyphen. A pattern that leaves nothing gives the
    template's name.
.PARAMETER Pattern
    The pattern.
.PARAMETER TemplatePath
    The template.
.PARAMETER Value
    What each field says, as Get-SpoWordFieldValue returns it.
.OUTPUTS
    The name, without an extension.
.EXAMPLE
    Get-SpoWordFileName -Pattern '{Day} {template}' -TemplatePath ./Letter.dotx -Value @{ Day = '2026-11-19' }
#>
function Get-SpoWordFileName {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [string]$Pattern,

        [Parameter(Mandatory)]
        [string]$TemplatePath,

        [Parameter()]
        [hashtable]$Value = @{}
    )

    $template = [System.IO.Path]::GetFileNameWithoutExtension($TemplatePath)
    $said = $Value

    $name = [regex]::Replace($Pattern, '\{(?<what>[^{}:]+)(:(?<format>[^{}]*))?\}', [System.Text.RegularExpressions.MatchEvaluator] {
            param($found)
            $what = $found.Groups['what'].Value
            if ($what -eq 'template') { return $template }
            if ($what -eq 'today') {
                $format = $found.Groups['format'].Value
                if (-not $format) { $format = 'yyyy-MM-dd' }
                return (Get-Date).ToString($format)
            }
            return @("$($said[$what])" -split "`r?`n")[0]
        })

    # Slashes and the rest, on this system or on Windows, where it may travel to.
    $name = [regex]::Replace($name, '[<>:"/\\|?*\x00-\x1f]', '-')
    $name = [regex]::Replace($name, '\s+', ' ').Trim(' ', '.', '-', '_')
    if ($name.Length -gt 150) { $name = $name.Substring(0, 150).Trim(' ', '.') }
    if (-not $name) { return $template }

    return $name
}
