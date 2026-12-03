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

    -Field writes into the fields of the template, which Get-SpoTemplateField
    lists, so that nothing is left for the person to type.
.PARAMETER TemplatePath
    The template or document on this computer, a .dotx or .docx.
    Save-SpoTemplate fetches one.
.PARAMETER Path
    The .docx to make. Parent directories are created.
.PARAMETER Field
    What to write into fields: the name of each, as Get-SpoTemplateField gives it,
    to its text. A new line in the text is a line break in the field. A name the
    template has no field for is an error, and nothing is made.
.OUTPUTS
    The path of the new document.
.EXAMPLE
    $document = New-SpoTemplateDocument -TemplatePath ./Letter.dotx -Path ./Letter-November.docx
    Invoke-Item $document
.EXAMPLE
    New-SpoTemplateDocument -TemplatePath ./Minutes.dotx -Path ./Minutes.docx -Field @{ Place = 'Town hall'; Present = "- Pat`n- Alex" }
.LINK
    Get-SpoTemplateField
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
        [string]$Path,

        [Parameter()]
        [hashtable]$Field = @{}
    )

    $template = Read-SpoWordDocument -Path $TemplatePath
    $target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)

    if ([System.IO.Path]::GetExtension($target) -ne '.docx') {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Document.Extension' $target))
    }
    if (Test-Path -LiteralPath $target) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Document.Exists' $target))
    }

    # Every name has to be one the template has, before anything is made.
    $fields = @(Get-SpoWordField -Document $template)
    $unknown = @($Field.Keys | Where-Object { $_ -notin $fields.Name })
    if ($unknown.Count -gt 0) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Field.Unknown' ($unknown -join ', ') (@($fields.Name) -join ', ')))
    }
    if (-not $PSCmdlet.ShouldProcess($target, (Get-O365String 'Word.Document.Create'))) { return }

    foreach ($one in $fields) {
        if ($Field.ContainsKey($one.Name)) { Edit-SpoWordField -Field $one -Text "$($Field[$one.Name])" -Confirm:$false }
    }

    $directory = Split-Path -Parent $target
    if (-not (Test-Path -LiteralPath $directory)) { $null = New-Item -Path $directory -ItemType Directory -Force }
    $written = @(if ($Field.Count -gt 0) { $template.Part.Keys | Where-Object { $_ -notin 'word/styles.xml', 'word/numbering.xml' } })
    Save-SpoWordDocument -Document $template -Path $target -Part $written

    return $target
}
