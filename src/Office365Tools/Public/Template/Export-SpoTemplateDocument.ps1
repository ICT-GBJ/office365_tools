<#
.SYNOPSIS
    Writes a list into a Word document where its placeholders say, and makes a
    PDF of it.
.DESCRIPTION
    The last step of filling a template; Get-SpoTemplateDraft is the one before.
    The rows are written into a copy of the document: the blocks once for every
    row, everything a person typed left as it is. Word turns that copy into a
    PDF, and the PDF is read back and searched for every value of every column
    of the view, apart from those the document leaves out with "without". It is
    searched for what the list holds, not only for what was written, so a value
    that was lost on the way is reported.

    A column the document names nowhere is not dropped: its values are written
    below each item, and a warning names it.

    The document given is not changed. Needs Word on this computer. The filled
    copy is made in a temporary folder under the PDF's name, which a document may
    print, and removed afterwards unless -KeepDocument is given.
.PARAMETER Draft
    The draft, as Get-SpoTemplateDraft returns it.
.PARAMETER Path
    The PDF to write. Parent directories are created.
.PARAMETER Folder
    Folder to write the PDF in, under the document's name. A name already taken
    gets the time added.
.PARAMETER ParentTitle
    Number to title, for the items in the draft's Parent. An item without one
    gets an ellipsis.
.PARAMETER DateFormat
    How a date is written where its placeholder names no format. Omitted: as
    Windows writes a short date.
.PARAMETER KeepDocument
    Keep the filled Word file beside the PDF.
.PARAMETER SkipVerification
    Do not read the PDF back and check it.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplateExport': Path, DocumentPath, Printed,
    RowCount, PageCount, Verified, Finding and Warning.
.EXAMPLE
    Export-SpoTemplateDocument -Draft $draft -Folder out -KeepDocument
.EXAMPLE
    Export-SpoTemplateDocument -Draft $draft -Path out/letter.pdf -ParentTitle @{ '4' = 'Finance' }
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
        [hashtable]$ParentTitle = @{},

        [Parameter()]
        [ValidateNotNullOrEmpty()]
        [string]$DateFormat = [cultureinfo]::CurrentCulture.DateTimeFormat.ShortDatePattern,

        [Parameter()]
        [switch]$KeepDocument,

        [Parameter()]
        [switch]$SkipVerification
    )

    $taken = { param([string]$File) Join-Path (Split-Path -Parent $File) "$([System.IO.Path]::GetFileNameWithoutExtension($File))-$(Get-Date -Format 'HHmmss')$([System.IO.Path]::GetExtension($File))" }
    if ($PSCmdlet.ParameterSetName -eq 'Folder') {
        $directory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Folder)
        $Path = Join-Path $directory "$([System.IO.Path]::GetFileNameWithoutExtension($Draft.Path)).pdf"
        if (Test-Path -LiteralPath $Path) { $Path = & $taken $Path }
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

    # Read afresh: writing changes what was read, and the person may have edited
    # the document since the draft.
    $document = Read-SpoWordDocument -Path $Draft.Path
    $plan = Get-SpoWordPlan -Document $document
    $resolved = Resolve-SpoWordPlan -Plan $plan -Column $Draft.Field
    $problems = @($plan.Problem) + @($resolved.Problem) | Where-Object { $_ }
    if (@($problems).Count -gt 0) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Template.Problems' (@($problems) -join ' ')))
    }
    if ($plan.Block.Count -eq 0) { throw [System.InvalidOperationException]::new((Get-O365String 'Word.Template.NoBlock')) }
    $unread = @(Get-SpoWordNamedColumn -Resolved $resolved | Where-Object { $_ -notin $Draft.Read })
    if ($unread.Count -gt 0) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Template.Changed' ($unread -join ', ')))
    }
    $unfilled = @(Get-SpoWordUnfilled -Document $document)

    $work = Join-Path ([System.IO.Path]::GetTempPath()) "o365tools-word-$([guid]::NewGuid().ToString('N'))"
    $null = New-Item -Path $work -ItemType Directory -Force
    try {
        $filled = Join-Path $work "$([System.IO.Path]::GetFileNameWithoutExtension($pdf)).docx"
        $written = Write-SpoWordList -Document $document -Plan $plan -Resolved $resolved -Row $Draft.Row `
            -Column $Draft.Column -Header $Draft.Header -RichText $Draft.RichText -DateFormat $DateFormat `
            -ParentTitle $ParentTitle -Path $filled

        $directory = Split-Path -Parent $pdf
        if (-not (Test-Path -LiteralPath $directory)) { $null = New-Item -Path $directory -ItemType Directory -Force }

        Convert-SpoWordToPdf -DocumentPath $filled -PdfPath $pdf

        if ($KeepDocument) {
            $keep = Join-Path $directory "$(Get-O365String 'Word.Export.FilledName' ([System.IO.Path]::GetFileNameWithoutExtension($pdf))).docx"
            if (Test-Path -LiteralPath $keep) { $keep = & $taken $keep }
            Copy-Item -LiteralPath $filled -Destination $keep
            $result.DocumentPath = $keep
        }
    }
    finally {
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }

    $result.Printed = $true
    $warnings = @(
        if (@($written.Appended).Count -gt 0) { Get-O365String 'Word.Warning.Below' (@($written.Appended) -join ', ') }
        foreach ($difference in $written.Numbering) { Get-O365String 'Word.Warning.Numbering' $difference.List $difference.Document }
        if ($unfilled.Count -gt 0) { Get-O365String 'Word.Warning.Unfilled' ($unfilled -join ', ') }
    )
    foreach ($warning in $warnings) { Write-O365Log $warning 'Warning' }
    $result.Warning += $warnings

    # What is not in the document is not in the PDF: the value, the row and the item
    # it is in, so that it can be found in the list.
    $findings = @(foreach ($lost in $written.Missing) {
            $url = ''
            if ($lost.Id -and $Draft.PSObject.Properties['ItemLink'] -and $Draft.ItemLink) { $url = $Draft.ItemLink -replace '\{ID\}', "$($lost.Id)" }
            $of = if ($lost.Label) { " ($($lost.Label))" } else { '' }
            New-SpoFinding -RuleId 'Word.NotWritten' -Severity Error -Scope Item -Target "$($lost.Row)" -List $Draft.Library `
                -Message (Get-O365String 'Rule.Word.NotWritten' $lost.Row $of $lost.Column $lost.Value) `
                -Detail @{ Row = $lost.Row; Column = $lost.Column; Value = $lost.Value; Label = $lost.Label; Id = $lost.Id; Url = $url }
        })

    if ($SkipVerification) {
        Write-O365Log (Get-O365String 'Pdf.Export.Unverified' $pdf) 'Warning'
    }
    else {
        if (@($written.Cell).Count -gt 0) {
            # A template may hyphenate, which the check has to allow for. A link
            # the document holds has to be one in the PDF too.
            $findings += @(Test-SpoPdfContent -Path $pdf -Cell $written.Cell -AllowHyphenation -Link @($written.Link))
        }
        $result.PageCount = (ConvertFrom-SpoPdfText -Path $pdf).PageCount
        $result.Verified = @($findings | Where-Object { $_.Severity -eq 'Error' -or $_.RuleId -in 'Pdf.NoTextLayer', 'Pdf.ExtractionSuspect' }).Count -eq 0
    }
    $result.Finding = $findings

    $errors = @($findings | Where-Object { $_.Severity -eq 'Error' }).Count
    Write-O365Log (Get-O365String 'Word.Export.Wrote' $pdf $result.RowCount $result.PageCount $errors) $(
        if ($errors -gt 0) { 'Warning' } else { 'Success' })

    [pscustomobject]$result
}
