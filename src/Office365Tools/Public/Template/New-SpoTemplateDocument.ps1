<#
.SYNOPSIS
    Makes a Word document from a template, to be filled in by hand.
.DESCRIPTION
    The first step of filling a template: the person opens the new document in
    Word, types what only a person knows into its fields and empty lines, and
    saves it. Get-SpoTemplateDraft and Export-SpoTemplateDocument then write the
    list where the placeholders say, into a copy of that document.

    The new file holds what the template holds, placeholders included. A file
    that is there already is not overwritten. Word is not needed.
.PARAMETER TemplatePath
    The template or document on this computer, a .dotx or .docx.
    Save-SpoTemplate fetches one.
.PARAMETER Path
    The .docx to make. Parent directories are created.
.OUTPUTS
    The path of the new document.
.EXAMPLE
    $document = New-SpoTemplateDocument -TemplatePath ./Letter.dotx -Path ./Letter-November.docx
    Invoke-Item $document
.LINK
    Get-SpoTemplateDraft
#>
function New-SpoTemplateDocument {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    [OutputType([string])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$TemplatePath,

        [Parameter(Mandatory, Position = 1)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    $template = Read-SpoWordDocument -Path $TemplatePath
    $target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)

    if ([System.IO.Path]::GetExtension($target) -ne '.docx') {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Document.Extension' $target))
    }
    if (Test-Path -LiteralPath $target) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Document.Exists' $target))
    }
    if (-not $PSCmdlet.ShouldProcess($target, (Get-O365String 'Word.Document.Create'))) { return }

    $directory = Split-Path -Parent $target
    if (-not (Test-Path -LiteralPath $directory)) { $null = New-Item -Path $directory -ItemType Directory -Force }
    Save-SpoWordDocument -Document $template -Path $target

    return $target
}
