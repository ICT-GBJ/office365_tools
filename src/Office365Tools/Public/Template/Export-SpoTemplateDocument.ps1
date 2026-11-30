<#
.SYNOPSIS
    Fills a Word template from a list view and makes a PDF of it.
.DESCRIPTION
    The second half of filling a template; Get-SpoTemplateDraft is the first.
    The rows, the answers and the entries go into a copy of the template, Word
    turns that into a PDF, and the PDF is read back and searched for every value
    of every column of the view, apart from those the mapping leaves out. It is
    searched for what the list holds, not only for what was written, so a value
    that was lost on the way is reported.

    A column the mapping gives no place is not dropped: its values are written
    below their rows, or at the end of the document, and a warning names it.

    A question without an answer takes what the list proposes, and failing that
    keeps the template's text.

    Needs Word on this computer. The Word file itself is made in a temporary
    folder under the PDF's name, which a template may print, and removed
    afterwards.
.PARAMETER Draft
    The draft, as Get-SpoTemplateDraft returns it.
.PARAMETER Path
    The PDF to write. Parent directories are created.
.PARAMETER Folder
    Folder to write the PDF in, named by the mapping's FileName pattern. A name
    already taken gets the time added.
.PARAMETER Answer
    Question id to text; several lines separated by line breaks.
.PARAMETER Entry
    By the id of a typed block: one hashtable for each entry, from the key of a
    part to its text.
.PARAMETER KeepDocument
    Keep the Word file beside the PDF.
.PARAMETER SkipVerification
    Do not read the PDF back and check it.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplateExport': Path, DocumentPath, Printed,
    RowCount, PageCount, Verified, Finding and Warning.
.EXAMPLE
    Export-SpoTemplateDocument -Draft $draft -Folder out -Answer @{ 'Field|Place' = 'Bern' }
.EXAMPLE
    $entries = @{ 'Body|5' = @(@{ '5.3' = '26/12'; '5.4' = 'Order chairs' }) }
    Export-SpoTemplateDocument -Draft $draft -Path out/letter.pdf -Entry $entries
.LINK
    Get-SpoTemplateDraft
#>
function Export-SpoTemplateDocument {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low', DefaultParameterSetName = 'Path')]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        $Draft,

        [Parameter(Mandatory, Position = 1, ParameterSetName = 'Path')]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [Parameter(Mandatory, ParameterSetName = 'Folder')]
        [ValidateNotNullOrEmpty()]
        [string]$Folder,

        [Parameter()]
        [hashtable]$Answer = @{},

        [Parameter()]
        [hashtable]$Entry = @{},

        [Parameter()]
        [switch]$KeepDocument,

        [Parameter()]
        [switch]$SkipVerification
    )

    # Read afresh each time: writing changes what was read.
    $template = Read-SpoWordTemplate -Path $Draft.TemplatePath

    if ($PSCmdlet.ParameterSetName -eq 'Folder') {
        $values = Get-SpoWordFieldValue -Mapping $Draft.Mapping -Row $Draft.Row -RichText $Draft.RichText -Answer $Answer
        $name = Get-SpoWordFileName -Pattern $Draft.Mapping.FileName -TemplatePath $Draft.TemplatePath -Value $values
        $directory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Folder)
        $Path = Join-Path $directory "$name.pdf"
        if (Test-Path -LiteralPath $Path) { $Path = Join-Path $directory "$name-$(Get-Date -Format 'HHmmss').pdf" }
    }

    $pdf = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $result = [ordered]@{
        PSTypeName   = 'Office365Tools.TemplateExport'
        Path         = $pdf
        DocumentPath = $null
        Printed      = $false
        RowCount     = $Draft.RowCount
        PageCount    = 0
        Verified     = $false
        Finding      = @()
        Warning      = @($Draft.Warning)
    }

    if (-not $PSCmdlet.ShouldProcess($pdf, (Get-O365String 'Word.Export.Action' $Draft.RowCount))) {
        return [pscustomobject]$result
    }

    $work = Join-Path ([System.IO.Path]::GetTempPath()) "o365tools-word-$([guid]::NewGuid().ToString('N'))"
    $null = New-Item -Path $work -ItemType Directory -Force
    try {
        $document = Join-Path $work "$([System.IO.Path]::GetFileNameWithoutExtension($pdf)).docx"
        $written = Write-SpoWordDocument -Template $template -Mapping $Draft.Mapping -Row $Draft.Row `
            -RichText $Draft.RichText -Answer $Answer -Entry $Entry -Column $Draft.Column -Header $Draft.Header -Path $document

        $directory = Split-Path -Parent $pdf
        if (-not (Test-Path -LiteralPath $directory)) { $null = New-Item -Path $directory -ItemType Directory -Force }

        Convert-SpoWordToPdf -DocumentPath $document -PdfPath $pdf

        if ($KeepDocument) {
            $result.DocumentPath = [System.IO.Path]::ChangeExtension($pdf, '.docx')
            Copy-Item -LiteralPath $document -Destination $result.DocumentPath -Force
        }
    }
    finally {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }

    $result.Printed = $true
    if (@($written.Appended).Count -gt 0) {
        $names = @($written.Appended) -join ', '
        $warning = if ($written.AtEnd) { Get-O365String 'Word.Warning.AtEnd' $names } else { Get-O365String 'Word.Warning.Below' $names }
        Write-O365Log $warning 'Warning'
        $result.Warning += $warning
    }
    foreach ($difference in $written.Numbering) {
        $warning = Get-O365String 'Word.Warning.Numbering' $difference.List $difference.Document
        Write-O365Log $warning 'Warning'
        $result.Warning += $warning
    }

    if ($SkipVerification) {
        Write-O365Log (Get-O365String 'Pdf.Export.Unverified' $pdf) 'Warning'
    }
    else {
        # What the list holds, read from the list, and what else was written.
        $wanted = @($Draft.Column | Where-Object { $_ -notin $Draft.Mapping.LeftOut -and $_ -notin $written.Replaced })
        $cells = @(Get-SpoWordExpectedCell -Row $Draft.Row -Column $wanted -RichText $Draft.RichText -DateFormat $Draft.Mapping.DateFormat |
                ForEach-Object {
                    $heading = if ($Draft.Header[$_.Column]) { $Draft.Header[$_.Column] } else { $_.Column }
                    [pscustomobject]@{ Row = $_.Row; Column = $heading; Text = $_.Text }
                }) + @($written.Cell)
        if ($cells.Count -gt 0) {
            # A template may hyphenate, which the check has to allow for.
            $result.Finding = @(Test-SpoPdfContent -Path $pdf -Cell $cells -AllowHyphenation)
        }
        $result.PageCount = (ConvertFrom-SpoPdfText -Path $pdf).PageCount
        $result.Verified = @($result.Finding | Where-Object { $_.Severity -eq 'Error' -or $_.RuleId -in 'Pdf.NoTextLayer', 'Pdf.ExtractionSuspect' }).Count -eq 0
    }

    $errors = @($result.Finding | Where-Object { $_.Severity -eq 'Error' }).Count
    Write-O365Log (Get-O365String 'Word.Export.Wrote' $pdf $result.RowCount $result.PageCount $errors) $(
        if ($errors -gt 0) { 'Warning' } else { 'Success' })

    [pscustomobject]$result
}
