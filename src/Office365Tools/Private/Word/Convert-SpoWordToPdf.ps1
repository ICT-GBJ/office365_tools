<#
.SYNOPSIS
    Internal: turns a Word document into a PDF, with Word.
.DESCRIPTION
    Starts a Word of its own, hidden, with macros off and no questions, updates
    the fields (the file name and page numbers in the footer), exports the PDF
    and closes that Word again, also after an error. A Word the person has open
    is left alone. The PDF is exported, not printed: the links of the document
    are clickable in it.
.PARAMETER DocumentPath
    The .docx.
.PARAMETER PdfPath
    The PDF to write. Overwritten if it exists.
.EXAMPLE
    Convert-SpoWordToPdf -DocumentPath ./letter.docx -PdfPath ./letter.pdf
#>
function Convert-SpoWordToPdf {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$DocumentPath,

        [Parameter(Mandatory)]
        [string]$PdfPath
    )

    $source = (Resolve-Path -LiteralPath $DocumentPath).Path
    $target = [System.IO.Path]::GetFullPath($PdfPath)
    if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }

    try {
        $word = New-Object -ComObject Word.Application
    }
    catch {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Pdf.Missing' $_.Exception.Message), $_.Exception)
    }

    $document = $null
    try {
        $word.Visible = $false
        $word.DisplayAlerts = 0
        # msoAutomationSecurityForceDisable: no macro runs, whatever a file holds.
        $word.AutomationSecurity = 3

        # Not converting, not read-only (fields are updated), not in the recent files.
        $document = $word.Documents.Open($source, $false, $false, $false)

        $null = $document.Fields.Update()
        foreach ($section in $document.Sections) {
            foreach ($set in $section.Headers, $section.Footers) {
                foreach ($part in $set) { $null = $part.Range.Fields.Update() }
            }
        }

        # 17: wdExportFormatPDF.
        $document.ExportAsFixedFormat($target, 17)
    }
    finally {
        # 0: wdDoNotSaveChanges.
        if ($document) { try { $document.Close(0) } catch { Write-Verbose $_.Exception.Message } }
        try { $word.Quit(0) } catch { Write-Verbose $_.Exception.Message }
        if ([System.Runtime.InteropServices.Marshal]::IsComObject($word)) {
            $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
        }
    }

    if (-not (Test-Path -LiteralPath $target)) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Pdf.NotWritten' $target))
    }
}
