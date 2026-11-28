<#
.SYNOPSIS
    Prints a SharePoint list to PDF with a fixed page layout, then verifies
    that every value reached the page.
.DESCRIPTION
    Printing a list from the browser does not produce a document you can rely
    on. The modern list is a virtualised grid: what goes to the printer is
    what was scrolled into view, laid out for the window it was in, at the zoom
    level the window happened to be at. Change the zoom and the column widths
    change, which changes which text is cut off at the right margin -- and
    nothing tells you that anything was cut off. That is the actual problem
    with printing SharePoint by hand, and it is why the same list printed twice
    comes out differently.

    So this does not print the list. It reads the items, renders its own page
    -- a plain table sized in points and millimetres, with a header row that
    repeats, rows that never split across a page, and cells that wrap instead
    of clipping -- and has a headless browser convert that to PDF with the
    device scale factor pinned to 1. Nothing in the pipeline depends on a
    window size, a zoom level, or which browser tab was in front.

    Then it checks its own work. The PDF's text is read back out and every
    printed value is looked for in it, so 'everything is on there' is something
    the command establishes rather than something you hope. The result carries
    the findings; -SkipVerification opts out, and nothing else does.

    Layout is customisable at three levels: the parameters below for the
    ordinary cases (paper, orientation, font size, column widths, grouping),
    -Css for a rule the parameters do not cover, and -CellFormatter for a value
    that should print as something other than itself. Every cell carries a
    'col-<column>' class, so -Css can address one column.

    Objects other than list items are accepted on the pipeline, so the output
    of any command in this module -- findings, a permission report, a Document
    Set register -- prints the same way.

    Needs Microsoft Edge, Chrome, or another Chromium-based browser. It is
    used headless and offline; nothing is uploaded anywhere.
.PARAMETER Library
    Title, URL name, or GUID of the list to print.
.PARAMETER InputObject
    Objects to print, instead of a list. Whatever properties they have become
    the columns.
.PARAMETER Path
    Where to write the PDF. Parent directories are created.
.PARAMETER View
    Print the columns of this list view, in its order, filtered and sorted by
    its query -- so the PDF matches what the view shows on screen. Give the
    view's title, as the view picker shows it, or its GUID; the title is
    mapped to the view's id. Get-SpoListView lists the choices.
.PARAMETER Field
    Internal names of the columns to print, in order. Overrides -View's
    columns. Omitted, the view's columns or the list's visible columns are
    used.
.PARAMETER SortBy
    Columns to sort the rows by before printing, the most important first, by
    heading or internal name. A column that is not printed can be named too.
    Numbers inside text sort as numbers (2 before 10, 4.2 before 4.10), and
    rows with nothing in a column come last. Omitted: the view's order.
.PARAMETER Descending
    Reverse the sort.
.PARAMETER Title
    Document heading. Defaults to the list title.
.PARAMETER Subtitle
    Second line under the heading -- what the selection is, who it is for.
.PARAMETER ExportedBy
    Who made the export, printed at the top of the first page. A list is
    printed with the display name of the signed-in user when this is omitted.
.PARAMETER Reason
    Why the export was made, printed at the top of the first page. Left out
    when empty.
.PARAMETER GroupBy
    Print one sub-table per distinct value of this column, each with its own
    repeating header.
.PARAMETER GroupByNumber
    Group numbered sub-items under their item: with a column holding 4, 4.1 and
    4.2, one sub-table holds all three. Named by heading or internal name; it
    need not be printed. Without -SortBy the rows are sorted by this column.
    Not together with -GroupBy.
.PARAMETER Orientation
    Landscape (the default, and what a list with more than four columns needs)
    or Portrait.
.PARAMETER PaperSize
    A3, A4, A5, Letter or Legal.
.PARAMETER Margin
    Page margin as a CSS length, e.g. '12mm'.
.PARAMETER FontSize
    Body font size in points. Lower it before reaching for A3. When it is not
    given and a list has so many columns that they do not fit the page at the
    default, the size is lowered by itself, to 6 at the least.
.PARAMETER ColumnWidth
    Column name to CSS width, e.g. @{ Title = '25%' }. A hint: a column still
    grows rather than clipping its contents.
.PARAMETER Css
    Extra CSS appended to the document's stylesheet, so it wins over the
    defaults.
.PARAMETER CellFormatter
    Script block called per cell with the value and the column name, returning
    the text to print. In a list, the value of a person, lookup or link column is
    the SharePoint value behind the cell, not text: returned as it is, it prints
    as the cell would without a formatter, and its properties (LookupValue, Url)
    are there to build text from.
.PARAMETER LinkColumn
    Column name to URL template, making that column's cells clickable in the
    PDF. '{Name}' is replaced with that column's value from the row, escaped
    for a URL; '{Name:raw}' inserts it verbatim. Only http, https, mailto and
    tel are printed as links.
.PARAMETER LinkFormatter
    Script block called per cell with the value, the column name and the row,
    returning a URL or nothing. For links the templates cannot express.
.PARAMETER ItemLink
    Name of a printed column whose cells should link back to the list item they
    came from. The display form URL is worked out from the list.
.PARAMETER NoAutoLink
    Do not turn values that are already URLs or email addresses into links.
    Hyperlink columns then print as plain text.
.PARAMETER DateFormat
    Format for date columns. Dates carrying a time also print the time.
.PARAMETER RowNumber
    Print a leading number column, which is what makes checking the paper copy
    against the row count possible by eye.
.PARAMETER PageFooter
    Keep the browser's own header and footer, which carry the title, the date
    and 'page n of m'. Off by default because it also prints the temporary
    file's path. It is the only way to get page numbers -- Chromium has no CSS
    counter for them.
.PARAMETER KeepHtml
    Keep the intermediate HTML next to the PDF. This is the file to open when
    a layout needs adjusting: reload it in a browser, print to PDF, compare.
.PARAMETER SkipVerification
    Do not read the PDF back and check it. Faster, and blind.
.PARAMETER Sample
    Verify this many rows, chosen at random, rather than all of them.
.PARAMETER BrowserPath
    Full path to msedge.exe or chrome.exe, when it is somewhere unusual.
.PARAMETER TimeoutSecond
    How long to give the browser before giving up on it.
.PARAMETER PageSize
    Items fetched per request when reading the list.
.OUTPUTS
    PSCustomObject with Path, RowCount, ColumnCount, PageCount, Digest,
    LinkCount, Verified, Finding and ExportedBy.
.EXAMPLE
    Export-SpoListPdf -Library 'Aufgaben und Dienste' -Path out/dienste.pdf
    Prints every visible column of the list, A4 landscape, and verifies it.
.EXAMPLE
    Export-SpoListPdf -Library Duties -View 'Aktuelle Saison' -Path out/saison.pdf `
        -GroupBy Gefaess -RowNumber -Subtitle 'Saison 2026/27'
    Prints what the view shows, grouped, with numbered rows.
.EXAMPLE
    $export = Export-SpoListPdf -Library Duties -Path out/duties.pdf
    $export.Finding | Export-SpoReport -Path out/duties-check.html
    Keeps the verification result as a report of its own.
.EXAMPLE
    Get-SpoDocumentSetMismatch -Library Projekte |
        Export-SpoListPdf -Path out/drift.pdf -Field Target, Message -Orientation Portrait
    Prints another command's output rather than a list.
.EXAMPLE
    Export-SpoListPdf -Library 'ICT Support Ticket' -View 'Ungeschlossene Tickets' `
        -Path out/tickets.pdf -ItemLink Title
    Every title in the PDF is a live link back to its item in SharePoint.
.EXAMPLE
    Export-SpoListPdf -Library Duties -Path out/duties.pdf -FontSize 7 `
        -ColumnWidth @{ Bemerkungen = '30%' } -Css 'td.col-datum { white-space: nowrap; }'
    Custom layout: smaller type, a wider notes column, dates kept on one line.
.LINK
    Get-SpoListView
.LINK
    Test-SpoPdfContent
.LINK
    Export-SpoReport
.LINK
    Export-SpoListItem
#>
function Export-SpoListPdf {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low', DefaultParameterSetName = 'List')]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0, ParameterSetName = 'List')]
        [ValidateNotNullOrEmpty()]
        [Alias('List', 'LibraryName')]
        [string]$Library,

        [Parameter(Mandatory, ValueFromPipeline, ParameterSetName = 'Object')]
        [AllowNull()]
        [psobject]$InputObject,

        [Parameter(Mandatory, Position = 1)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [Parameter(ParameterSetName = 'List')]
        [string]$View,

        [Parameter()]
        [Alias('Column')]
        [string[]]$Field,

        [Parameter()]
        [string[]]$SortBy,

        [Parameter()]
        [switch]$Descending,

        [Parameter()]
        [string]$Title,

        [Parameter()]
        [string]$Subtitle,

        [Parameter()]
        [string]$ExportedBy,

        [Parameter()]
        [string]$Reason,

        [Parameter()]
        [string]$GroupBy,

        [Parameter()]
        [string]$GroupByNumber,

        [Parameter()]
        [ValidateSet('Portrait', 'Landscape')]
        [string]$Orientation = 'Landscape',

        [Parameter()]
        [ValidateSet('A3', 'A4', 'A5', 'Letter', 'Legal')]
        [string]$PaperSize = 'A4',

        [Parameter()]
        [ValidatePattern('^\d+(\.\d+)?(mm|cm|in|pt|px)$')]
        [string]$Margin = '12mm',

        [Parameter()]
        [ValidateRange(4.0, 24.0)]
        [double]$FontSize = 8.5,

        [Parameter()]
        [hashtable]$ColumnWidth = @{},

        [Parameter()]
        [string]$Css,

        [Parameter()]
        [scriptblock]$CellFormatter,

        [Parameter()]
        [string]$DateFormat = 'yyyy-MM-dd',

        [Parameter()]
        [hashtable]$LinkColumn = @{},

        [Parameter()]
        [scriptblock]$LinkFormatter,

        [Parameter(ParameterSetName = 'List')]
        [string]$ItemLink,

        [Parameter()]
        [switch]$NoAutoLink,

        [Parameter()]
        [switch]$RowNumber,

        [Parameter()]
        [switch]$PageFooter,

        [Parameter()]
        [switch]$KeepHtml,

        [Parameter()]
        [switch]$SkipVerification,

        [Parameter()]
        [ValidateRange(1, [int]::MaxValue)]
        [int]$Sample,

        [Parameter()]
        [string]$BrowserPath,

        [Parameter()]
        [ValidateRange(5, 3600)]
        [int]$TimeoutSecond = 180,

        [Parameter()]
        [ValidateRange(1, 5000)]
        [int]$PageSize = 500
    )

    begin {
        $collected = [System.Collections.Generic.List[object]]::new()
    }

    process {
        if ($PSCmdlet.ParameterSetName -eq 'Object' -and $null -ne $InputObject) {
            $collected.Add($InputObject)
        }
    }

    end {
        $started = Get-Date

        if ($GroupBy -and $GroupByNumber) {
            throw [System.ArgumentException]::new((Get-O365String 'Pdf.Group.Both'))
        }

        # -------------------------------------------------------------------
        # Rows, columns, and the headings to print above them.
        # -------------------------------------------------------------------
        $header = @{}
        $documentTitle = $Title

        if ($PSCmdlet.ParameterSetName -eq 'List') {
            $selection = Resolve-SpoListSelection -Library $Library -View $View -Field $Field
            $list = $selection.List
            $columns = @($selection.Column)
            $header = $selection.Header
            $richColumns = @($selection.RichText)
            $viewTitle = $selection.ViewTitle

            if (-not $documentTitle) {
                $documentTitle = if ($viewTitle) { "$($list.Title) - $viewTitle" } else { $list.Title }
            }

            # -ItemLink: the column that should take the reader back to the
            # item it came from. Built here rather than by the caller, because
            # the display form URL is the part nobody wants to hand-write.
            if ($ItemLink) {
                if ($ItemLink -notin $columns) {
                    throw [System.InvalidOperationException]::new(
                        (Get-O365String 'Pdf.Export.ItemLinkNotColumn' $ItemLink ($columns -join ', '))
                    )
                }

                $displayForm = ''
                try {
                    $displayForm = [string](Get-PnPProperty -ClientObject $list -Property DefaultDisplayFormUrl -ErrorAction Stop)
                }
                catch {
                    Write-O365Log (Get-O365String 'Pdf.Export.DisplayFormFailed' $list.Title $_.Exception.Message) 'Info'
                }

                $site = [string]$script:O365State.SiteUrl
                $origin = if ($site) { ([uri]$site).GetLeftPart([System.UriPartial]::Authority) } else { '' }

                $template = if ($displayForm -and $origin) {
                    "$origin$displayForm`?ID={ID}"
                }
                elseif ($site) {
                    # Every list has this route whether or not it has a form of
                    # its own, so it is the fallback rather than the default.
                    "$($site.TrimEnd('/'))/_layouts/15/listform.aspx?PageType=4&ListId=$($list.Id)&ID={ID}"
                }
                else {
                    ''
                }

                # A caller's own -LinkColumn for the same column wins: it was
                # asked for explicitly, this was inferred.
                if ($template -and -not $LinkColumn.ContainsKey($ItemLink)) {
                    $LinkColumn = $LinkColumn.Clone()
                    $LinkColumn[$ItemLink] = $template
                }
            }

            # Found before the items are read, so a mistyped name costs nothing.
            $headings = @($columns | ForEach-Object { $header[$_] }) -join ', '
            $sortColumns = @(foreach ($name in @($SortBy | Where-Object { $_ })) {
                    $found = Resolve-SpoColumnName -Name $name -Header $header -Prefer $columns
                    if (-not $found) {
                        throw [System.InvalidOperationException]::new((Get-O365String 'Pdf.Sort.Unknown' $name $headings))
                    }
                    $found
                })
            $numberColumn = ''
            if ($GroupByNumber) {
                $numberColumn = Resolve-SpoColumnName -Name $GroupByNumber -Header $header -Prefer $columns
                if (-not $numberColumn) {
                    throw [System.InvalidOperationException]::new((Get-O365String 'Pdf.Group.Unknown' $GroupByNumber $headings))
                }
            }
            # Groups read best in the order of their numbers.
            if ($numberColumn -and $sortColumns.Count -eq 0) { $sortColumns = @($numberColumn) }

            $rows = @(Read-SpoListRow -Selection $selection -PageSize $PageSize -Also @(@($sortColumns) + $numberColumn))
        }
        else {
            $rows = @($collected)
            $richColumns = @()
            $viewTitle = ''
            if (-not $documentTitle) { $documentTitle = 'Report' }

            $columns = if ($Field) {
                $Field
            }
            elseif ($rows.Count -gt 0) {
                @($rows[0].PSObject.Properties |
                        Where-Object { $_.Name -notlike 'PS*' -and $_.Name -ne 'Detail' } |
                        ForEach-Object { $_.Name })
            }
            else {
                @('Value')
            }

            $numberColumn = "$GroupByNumber"
            $sortColumns = @($SortBy | Where-Object { $_ })
            if ($numberColumn -and $sortColumns.Count -eq 0) { $sortColumns = @($numberColumn) }
        }

        if ($sortColumns.Count -gt 0) {
            $rows = @(Get-SpoSortedRow -Row $rows -By $sortColumns -Descending:$Descending)

            $first = $sortColumns[0]
            $blank = @($rows | Where-Object { $null -eq (ConvertTo-SpoSortKey -Value $_.PSObject.Properties[$first]?.Value) }).Count
            if ($blank -gt 0) {
                $heading = if ($header.ContainsKey($first)) { $header[$first] } else { $first }
                Write-O365Log (Get-O365String 'Pdf.Sort.Blank' $blank $heading) 'Info'
            }
        }

        if ($GroupBy -and $GroupBy -notin $columns) {
            Write-O365Log (Get-O365String 'Pdf.Export.GroupNotColumn' $GroupBy) 'Info'
        }

        # -------------------------------------------------------------------
        # Render.
        # -------------------------------------------------------------------
        # Who made this, and where from, for the block at the top of page one.
        $exportedBy = $ExportedBy
        $source = ''

        if ($PSCmdlet.ParameterSetName -eq 'List') {
            if (-not $exportedBy) {
                try {
                    $exportedBy = [string](Get-PnPWeb -Includes CurrentUser).CurrentUser.Title
                }
                catch {
                    Write-O365Log (Get-O365String 'Pdf.Export.UserUnknown' $_.Exception.Message) 'Info'
                }
            }

            $source = (@([string]$script:O365State.SiteUrl, [string]$list.Title, $viewTitle) |
                    Where-Object { $_ }) -join " $([char]0x00B7) "
        }

        # The size only when one was asked for: left out, the renderer may lower
        # it so that many columns fit the page.
        $fontArgument = @{}
        if ($PSBoundParameters.ContainsKey('FontSize')) { $fontArgument['FontSize'] = $FontSize }

        $render = ConvertTo-SpoPrintHtml -Row $rows -Column $columns -Header $header `
            -Title $documentTitle -Subtitle $Subtitle -Orientation $Orientation -PaperSize $PaperSize `
            -Margin $Margin @fontArgument -GroupBy $GroupBy -GroupByNumber $numberColumn -ColumnWidth $ColumnWidth `
            -Css $Css -CellFormatter $CellFormatter -DateFormat $DateFormat -RowNumber:$RowNumber `
            -LinkColumn $LinkColumn -LinkFormatter $LinkFormatter -NoAutoLink:$NoAutoLink `
            -RichText $richColumns -ExportedBy $exportedBy -Reason $Reason -Source $source -ExportedAt $started

        $directory = Split-Path -Parent $Path
        if ($directory -and -not (Test-Path -LiteralPath $directory)) {
            $null = New-Item -Path $directory -ItemType Directory -Force -WhatIf:$false
        }

        $pdfPath = [System.IO.Path]::GetFullPath($Path)

        $htmlPath = if ($KeepHtml) {
            [System.IO.Path]::ChangeExtension($pdfPath, '.html')
        }
        else {
            Join-Path ([System.IO.Path]::GetTempPath()) "o365tools-print-$([guid]::NewGuid()).html"
        }

        # -WhatIf:$false, because this is the input to the print rather than
        # the output of the command. Under -WhatIf it is written, read once,
        # and removed.
        Set-Content -LiteralPath $htmlPath -Value $render.Html -Encoding utf8 -WhatIf:$false

        try {
            if (-not $PSCmdlet.ShouldProcess($pdfPath, (Get-O365String 'Pdf.Export.Action' $render.RowCount $columns.Count))) {
                return [pscustomobject]@{
                    PSTypeName  = 'Office365Tools.PdfExport'
                    Path        = $pdfPath
                    HtmlPath    = $(if ($KeepHtml) { $htmlPath } else { $null })
                    Printed     = $false
                    RowCount    = $render.RowCount
                    ColumnCount = $columns.Count
                    Column      = $columns
                    PageCount   = 0
                    Digest      = $render.Digest
                    LinkCount   = @($render.Link).Count
                    Verified    = $false
                    Finding     = @()
                    ExportedBy  = $exportedBy
                    Browser     = $null
                    Duration    = (Get-Date) - $started
                }
            }

            $print = Invoke-SpoBrowserPrint -HtmlPath $htmlPath -Path $pdfPath `
                -BrowserPath $BrowserPath -TimeoutSecond $TimeoutSecond -PageFooter:$PageFooter
        }
        finally {
            if (-not $KeepHtml) {
                # -WhatIf:$false to match the write above: this is our own
                # temporary file, and a preview that declines to delete it
                # both narrates a file the user never asked about and leaves
                # it behind.
                Remove-Item -LiteralPath $htmlPath -Force -ErrorAction SilentlyContinue -WhatIf:$false
            }
        }

        # -------------------------------------------------------------------
        # Check it.
        # -------------------------------------------------------------------
        $findings = @()
        $pageCount = 0

        if ($SkipVerification) {
            Write-O365Log (Get-O365String 'Pdf.Export.Unverified' $pdfPath) 'Warning'
        }
        else {
            $verifyArguments = @{
                Path             = $pdfPath
                Cell             = $render.Cell
                Attestation      = $render.Attestation
                ExpectedRowCount = $render.RowCount
            }
            if (@($render.Link).Count -gt 0) { $verifyArguments['Link'] = $render.Link }
            if ($Sample) { $verifyArguments['Sample'] = $Sample }

            $findings = @(Test-SpoPdfContent @verifyArguments)
            $pageCount = (ConvertFrom-SpoPdfText -Path $pdfPath).PageCount
        }

        $errors = @($findings | Where-Object Severity -eq 'Error')
        $inconclusive = @($findings | Where-Object RuleId -in 'Pdf.NoTextLayer', 'Pdf.ExtractionSuspect')

        $verified = -not $SkipVerification -and $errors.Count -eq 0 -and $inconclusive.Count -eq 0

        Write-O365Log (
            (Get-O365String 'Pdf.Export.Wrote' $pdfPath $render.RowCount $columns.Count $pageCount $errors.Count)
        ) $(if ($errors.Count -gt 0) { 'Warning' } else { 'Success' })

        [pscustomobject]@{
            PSTypeName  = 'Office365Tools.PdfExport'
            Path        = $pdfPath
            HtmlPath    = $(if ($KeepHtml) { $htmlPath } else { $null })
            Printed     = $true
            RowCount    = $render.RowCount
            ColumnCount = $columns.Count
            Column      = $columns
            PageCount   = $pageCount
            Digest      = $render.Digest
            LinkCount   = @($render.Link).Count
            Verified    = $verified
            Finding     = $findings
            ExportedBy  = $exportedBy
            Browser     = $print.Browser
            Duration    = (Get-Date) - $started
        }
    }
}
