<#
.SYNOPSIS
    Signs in, asks which list and which view, and writes the list as a PDF.
.DESCRIPTION
    The PowerShell 7 half of "SharePoint list to PDF". Start-ListToPdf.ps1,
    which runs under Windows PowerShell 5.1, reads the settings, checks that
    PowerShell 7 and PnP.PowerShell are there and hands over to this script
    with everything it knows.

    What is not given is asked: the list from the lists of the site, the view
    from the stored views of that list (Enter takes the default view), and the
    reason for the export. The PDF is Export-SpoListPdf's, so every value on it
    has been looked for in the finished file.

    The folder the PDF is in opens only when the export worked -- on this
    computer, or in the browser when it was uploaded. A list with no rows writes
    no PDF, and a PDF that failed its own check is neither announced as finished
    nor uploaded.

    Exit codes: 0 done, 1 the export did not work, 2 the setup is wrong.
.PARAMETER SiteUrl
    Address of the SharePoint site.
.PARAMETER ClientId
    Entra application ID to sign in with.
.PARAMETER List
    Title or URL name of the list. Omitted: asked, from the lists of the site.
.PARAMETER View
    Title or GUID of a stored view. Omitted: asked, from the views of the list.
.PARAMETER SortBy
    Columns to sort by, by heading or internal name, separated by commas.
    Omitted: the view's order.
.PARAMETER GroupByNumber
    Column holding numbers such as 4 and 4.1; each item is printed with its
    sub-items under one heading. Omitted: no groups.
.PARAMETER OutputFolder
    Folder the PDF is written to, created when it is not there, or the address of
    a folder in a SharePoint document library to upload it to. A folder inside a
    copy of these tools is refused.
.PARAMETER AskTarget
    Ask where the PDF goes, offering -OutputFolder.
.PARAMETER Orientation
    Landscape (the default) or Portrait.
.PARAMETER PaperSize
    A4 (the default), A3, A5, Letter or Legal.
.PARAMETER Reason
    Why the list is exported; printed on the first page. Omitted: asked.
.PARAMETER NoReason
    Print no reason, and do not ask for one.
.PARAMETER Format
    Table: a table of the view's columns. Word: a Word template of your own,
    filled with the view's rows. Omitted: asked.
.PARAMETER TemplateUrl
    Address of the Word template, or its path. Omitted: asked.
.PARAMETER MappingPath
    File saying what goes into which place of the template. Omitted: the one
    kept for this template and list in the person's settings folder, which is
    written the first time.
.PARAMETER Language
    en, de or auto, for this run only.
.PARAMETER NoPrompt
    Never ask: take the default view, no reason, and fail where an answer is
    missing.
.EXAMPLE
    .\Invoke-ListToPdf.ps1 -SiteUrl https://contoso.sharepoint.com/sites/team -ClientId $id -OutputFolder C:\Reports
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$SiteUrl,

    [Parameter(Mandatory)]
    [string]$ClientId,

    [Parameter()]
    [string]$List,

    [Parameter()]
    [string]$View,

    [Parameter()]
    [string]$SortBy,

    [Parameter()]
    [string]$GroupByNumber,

    [Parameter(Mandatory)]
    [string]$OutputFolder,

    [Parameter()]
    [ValidateSet('Portrait', 'Landscape')]
    [string]$Orientation = 'Landscape',

    [Parameter()]
    [ValidateSet('A3', 'A4', 'A5', 'Letter', 'Legal')]
    [string]$PaperSize = 'A4',

    [Parameter()]
    [string]$Reason,

    [Parameter()]
    [switch]$NoReason,

    [Parameter()]
    [switch]$AskTarget,

    [Parameter()]
    [ValidateSet('Table', 'Word')]
    [string]$Format,

    [Parameter()]
    [string]$TemplateUrl,

    [Parameter()]
    [string]$MappingPath,

    [Parameter()]
    [ValidateSet('en', 'de', 'auto')]
    [string]$Language,

    [Parameter()]
    [switch]$NoPrompt
)

$ErrorActionPreference = 'Stop'

# Run from the launcher this is a fresh process and the module is not loaded;
# under a test it already is, and is left as it is.
if (-not (Get-Module -Name Office365Tools)) {
    Import-Module (Join-Path $PSScriptRoot '..' '..' 'src' 'Office365Tools' 'Office365Tools.psd1')
}

if ($Language) {
    Set-O365Language -Language $Language -SessionOnly -WhatIf:$false
}

# Where the tools may write: the same rule the other launcher scripts follow.
. (Join-Path $PSScriptRoot '..' '..' 'src' 'Office365Tools' 'Private' 'Shared' 'OutputPath.ps1')
. (Join-Path $PSScriptRoot '..' '..' 'src' 'Office365Tools' 'Private' 'Shared' 'ConsoleInput.ps1')

function Get-LauncherString {
    param(
        [Parameter(Mandatory, Position = 0)]
        [string]$Key,

        [Parameter(Position = 1, ValueFromRemainingArguments)]
        [object[]]$FormatArguments = @()
    )

    return (Get-O365String -ResourcePath (Join-Path $PSScriptRoot 'Resources') $Key @FormatArguments)
}

function Write-Problem {
    param(
        [string]$Title,
        [string[]]$Detail = @()
    )

    Write-Host ''
    Write-Host "  $Title" -ForegroundColor Red
    foreach ($line in $Detail) {
        Write-Host "  $line" -ForegroundColor Gray
    }
    Write-Host ''
}

# A numbered question. Enter takes the default; -NoPrompt takes it without
# asking. Returns the zero-based index chosen.
function Read-Choice {
    param(
        [string]$Question,
        [string[]]$Option,
        [int]$Default = 0
    )

    if ($NoPrompt) { return $Default }

    Write-Host ''
    Write-Host "  $Question" -ForegroundColor Cyan
    for ($i = 0; $i -lt $Option.Count; $i++) {
        Write-Host ('    {0,3}) {1}' -f ($i + 1), $Option[$i])
    }

    while ($true) {
        Write-Host ''
        $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Choice.Prompt' ($Default + 1) $Option.Count)))".Trim()

        if (-not $answer) { return $Default }

        $number = 0
        if ([int]::TryParse($answer, [ref]$number) -and $number -ge 1 -and $number -le $Option.Count) {
            return ($number - 1)
        }

        Clear-O365PendingInput
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Choice.Invalid' $Option.Count)) -ForegroundColor Yellow
    }
}

# Yes or No, No on Enter.
function Read-YesNo {
    param(
        [string]$Question
    )

    while ($true) {
        Write-Host ''
        $answer = "$(Read-Host ('  ' + $Question + ' ' + (Get-LauncherString 'ListPdf.Prompt.YesNo.DefaultNo')))".Trim()
        if (-not $answer -or $answer -in 'n', 'no', 'nein') { return $false }
        if ($answer -in 'y', 'yes', 'j', 'ja') { return $true }
        Clear-O365PendingInput
    }
}

# Shows every column with its width and asks which to change, until Enter.
# Returns the widths that were changed, column to width, such as @{ Title = '40mm' }.
function Read-ColumnWidth {
    param(
        [object[]]$Column
    )

    $changed = @{}
    while ($true) {
        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Width.Intro')) -ForegroundColor Cyan
        for ($i = 0; $i -lt $Column.Count; $i++) {
            $width = $Column[$i].Width
            if ($changed.ContainsKey($Column[$i].Column)) {
                $width = Get-LauncherString 'ListPdf.Run.Width.Changed' $changed[$Column[$i].Column]
            }
            Write-Host ('    {0,3}) {1}: {2}' -f ($i + 1), $Column[$i].Heading, $width)
        }

        Write-Host ''
        $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Width.Which')))".Trim()
        if (-not $answer) { return $changed }

        $number = 0
        if (-not [int]::TryParse($answer, [ref]$number) -or $number -lt 1 -or $number -gt $Column.Count) {
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Choice.Invalid' $Column.Count)) -ForegroundColor Yellow
            continue
        }
        $picked = $Column[$number - 1]

        while ($true) {
            $typed = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Width.New' $picked.Heading)))".Trim()
            if (-not $typed) { break }

            # Millimetres unless a percent sign says part of the page; a comma
            # is a decimal point.
            $match = [regex]::Match($typed, '^(?<n>\d{1,3}([.,]\d+)?)\s*(?<u>mm|%)?$')
            if ($match.Success) {
                $value = [double]::Parse($match.Groups['n'].Value.Replace(',', '.'), [cultureinfo]::InvariantCulture)
                $unit = if ($match.Groups['u'].Value) { $match.Groups['u'].Value } else { 'mm' }
                $most = if ($unit -eq '%') { 90 } else { 400 }
                if ($value -ge 5 -and $value -le $most) {
                    $changed[$picked.Column] = [string]::Format([cultureinfo]::InvariantCulture, '{0:0.#}{1}', $value, $unit)
                    break
                }
            }
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Width.Invalid')) -ForegroundColor Yellow
        }
    }
}

function Open-OutputFolder {
    param(
        [string]$Path
    )

    try {
        Start-Process -FilePath 'explorer.exe' -ArgumentList "/select,`"$Path`""
    }
    catch {
        Write-Verbose "Could not open the folder: $($_.Exception.Message)"
    }
}

# Why the PDF cannot go to -Target, as a title and its detail; nothing when it
# can. A SharePoint folder is only read here; it is reached after signing in.
function Get-TargetProblem {
    param(
        [string]$Target
    )

    if ($Target -match '^https?://') {
        $address = $null
        try { $address = ConvertFrom-SpoAddress -Address $Target }
        catch {
            return @{ Title = (Get-LauncherString 'ListPdf.Run.Target.NotFolder.Title' $Target); Detail = @($_.Exception.Message) }
        }
        if (-not $address.Library -or $address.Library -in 'Lists', 'SitePages') {
            return @{ Title = (Get-LauncherString 'ListPdf.Run.Target.NotFolder.Title' $Target); Detail = @() }
        }
        return
    }

    $copy = Get-O365ToolFolder -Path $Target
    if ($copy) {
        return @{
            Title  = (Get-LauncherString 'ListPdf.Run.Target.Inside.Title' $Target)
            Detail = @((Get-LauncherString 'ListPdf.Run.Target.Inside.Hint' $copy))
        }
    }

    try {
        $null = New-Item -ItemType Directory -Path $Target -Force
        $probe = Join-Path $Target ".write-test-$([guid]::NewGuid().ToString('N'))"
        [System.IO.File]::WriteAllText($probe, 'x')
        Remove-Item -LiteralPath $probe -Force
    }
    catch {
        return @{
            Title  = (Get-LauncherString 'ListPdf.Run.Folder.Title' $Target)
            Detail = @($_.Exception.Message, '', (Get-LauncherString 'ListPdf.Run.Folder.Hint'))
        }
    }
}

# What happens to a finished PDF: its folder is opened, or it is uploaded and
# the temporary copy removed. Returns the exit code.
function Complete-ToolExport {
    param(
        [string]$Path
    )

    if (-not $uploadTo) {
        Open-OutputFolder -Path $Path
        return 0
    }

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Upload.Uploading')) -ForegroundColor Cyan
    try {
        $sent = Add-SpoDocument -Path $Path -FolderUrl $uploadTo
    }
    catch {
        # Kept, so the work is not lost; it is the only copy.
        Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Upload.Failed.Title') `
            -Detail @($_.Exception.Message, '', (Get-LauncherString 'ListPdf.Run.Upload.Failed.Kept' $Path))
        return 1
    }

    Remove-Item -LiteralPath (Split-Path -Parent $Path) -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Upload.Done' $sent.Url)) -ForegroundColor Green
    try { Start-Process -FilePath $sent.FolderUrl }
    catch { Write-Verbose "Could not open the folder: $($_.Exception.Message)" }

    return 0
}

$pdfPath = $null
# The SharePoint folder the PDF goes to; empty for a folder on this computer.
$uploadTo = ''

# What the run was doing, so a failure can say where it was.
$step = ''

try {
    # -- Where does it go, and can it? Found out before signing in. ------------
    # Where nobody named a place, it is asked, and asked again until it will do.
    $ask = $AskTarget -and -not $NoPrompt
    if ($ask) {
        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Target.Question')) -ForegroundColor Cyan
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Target.Help' $OutputFolder)) -ForegroundColor Gray
    }

    while ($true) {
        $target = $OutputFolder
        if ($ask) {
            $typed = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Target.Prompt')))".Trim().Trim('"')
            if ($typed) { $target = $typed }
        }

        $problem = Get-TargetProblem -Target $target
        if (-not $problem) { break }

        Write-Problem -Title $problem.Title -Detail $problem.Detail
        if (-not $ask) { exit 2 }
        Clear-O365PendingInput
    }

    if ($target -match '^https?://') {
        # Made in a temporary folder, uploaded, and removed.
        $uploadTo = $target
        $OutputFolder = Join-Path ([System.IO.Path]::GetTempPath()) "o365tools-upload-$([guid]::NewGuid().ToString('N'))"
        $null = New-Item -ItemType Directory -Path $OutputFolder -Force
    }
    else {
        $OutputFolder = $target
    }

    # -- The address ---------------------------------------------------------
    # What people paste is whatever their browser shows: a list, a view, a page
    # inside the site. The site is what to sign in to; and a list the address
    # names is the list to print, so it need not be asked. An address that
    # cannot be read as one is used as it is, and the sign-in says what is wrong.
    $parsed = $null
    try { $parsed = ConvertFrom-SpoAddress -Address $SiteUrl } catch { Write-Verbose $_.Exception.Message }

    # A sharing link (the "Copy link" button) is refused by that reader, because
    # it is an opaque token and says nothing of the list. Its first part does
    # name the site -- /:x:/s/team/... is the site /sites/team -- and the site is
    # all that is needed here: the list is then asked for.
    if (-not $parsed) {
        $sharing = [regex]::Match($SiteUrl.Trim().Trim('"'), '^(?<origin>https://[^/\s]+)/:[a-z]:/(?<kind>[a-z])/(?<rest>[^?#\s]+)')
        if ($sharing.Success) {
            $first = @($sharing.Groups['rest'].Value -split '/')[0]
            $siteFromLink = switch ($sharing.Groups['kind'].Value) {
                's' { "$($sharing.Groups['origin'].Value)/sites/$first" }
                't' { "$($sharing.Groups['origin'].Value)/teams/$first" }
                default { $null }
            }

            if ($siteFromLink) {
                Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Address.Sharing' $siteFromLink)) -ForegroundColor Yellow
                $parsed = [pscustomobject]@{ SiteUrl = $siteFromLink; Library = $null; RemoteFolder = '' }
            }
        }
    }

    if ($parsed) {
        if ($parsed.SiteUrl.TrimEnd('/') -ne $SiteUrl.Trim().TrimEnd('/')) {
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Address.Site' $parsed.SiteUrl)) -ForegroundColor Gray
        }
        $given = $SiteUrl.Trim().Trim('"')
        $SiteUrl = $parsed.SiteUrl

        if (-not $List) {
            $named = $null
            if ($parsed.Library -eq 'Lists' -and $parsed.RemoteFolder) { $named = @($parsed.RemoteFolder -split '/')[0] }
            elseif ($parsed.Library -and $parsed.Library -notin 'Lists', 'SitePages') { $named = $parsed.Library }

            if ($named) {
                $List = $named
                Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Address.List' $List)) -ForegroundColor Gray

                # The address of a view of that list names the view as well.
                $viewId = [guid]::Empty
                $query = ''
                $address = $null
                if ([uri]::TryCreate($given, [System.UriKind]::Absolute, [ref]$address)) { $query = $address.Query }
                $named = "$([System.Web.HttpUtility]::ParseQueryString($query)['viewid'])".Trim('{', '}')
                if (-not $View -and [guid]::TryParse($named, [ref]$viewId)) {
                    $View = $viewId.ToString()
                    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Address.View')) -ForegroundColor Gray
                }
            }
        }
    }

    # -- Sign in ---------------------------------------------------------------
    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Connecting' $SiteUrl)) -ForegroundColor Cyan

    $step = Get-LauncherString 'ListPdf.Run.Step.Connect'
    Connect-O365 -SiteUrl $SiteUrl -ClientId $ClientId -Interactive:(-not $NoPrompt)

    # -- Which list ------------------------------------------------------------
    if (-not $List) {
        $step = Get-LauncherString 'ListPdf.Run.Step.Lists'
        $lists = @(Get-PnPList | Where-Object { -not $_.Hidden } | Sort-Object Title)

        if ($lists.Count -eq 0) {
            Write-Problem -Title (Get-LauncherString 'ListPdf.Run.List.None.Title' $SiteUrl)
            exit 1
        }

        if ($NoPrompt) {
            Write-Problem -Title (Get-LauncherString 'ListPdf.Run.List.Missing.Title')
            exit 2
        }

        $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Run.List.Question') -Option @($lists | ForEach-Object { $_.Title })
        $List = $lists[$picked].Title
    }

    # -- Which view ------------------------------------------------------------
    $step = Get-LauncherString 'ListPdf.Run.Step.Views' $List
    $chosenView = $null
    if ($View) {
        $chosenView = Get-SpoListView -Library $List -View $View
    }
    else {
        $views = @(Get-SpoListView -Library $List)

        if ($views.Count -gt 0) {
            $labels = @($views | ForEach-Object {
                    if ($_.DefaultView) { "$($_.Title)  $(Get-LauncherString 'ListPdf.Run.View.Default')" } else { $_.Title }
                })
            $default = [Math]::Max(0, @($views | ForEach-Object { $_.DefaultView }).IndexOf($true))

            $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Run.View.Question' $List) -Option $labels -Default $default
            $chosenView = $views[$picked]
        }
        else {
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.View.None')) -ForegroundColor Gray
        }
    }

    # -- What to make of it ------------------------------------------------------
    $chosenFormat = $Format
    if (-not $chosenFormat) {
        $formats = 'Table', 'Word'
        $picked = Read-Choice -Question (Get-LauncherString 'ListPdf.Run.Format.Question') -Option @(
            (Get-LauncherString 'ListPdf.Run.Format.Table'), (Get-LauncherString 'ListPdf.Run.Format.Word'))
        $chosenFormat = $formats[$picked]
    }

    # The Word output asks its own questions and writes its own file.
    if ($chosenFormat -eq 'Word') {
        . (Join-Path $PSScriptRoot 'Export-Template.ps1')
        $step = Get-LauncherString 'ListPdf.Run.Step.Word' $List
        $code = Invoke-TemplateExport -List $List -View $chosenView -TemplateUrl $TemplateUrl -MappingPath $MappingPath -OutputFolder $OutputFolder
        exit $code
    }

    # -- Why ---------------------------------------------------------------------
    $why = $Reason
    if (-not $why -and -not $NoReason -and -not $NoPrompt) {
        Write-Host ''
        $why = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Reason.Prompt')))".Trim()
    }

    # -- Print -------------------------------------------------------------------
    $name = $List
    if ($chosenView) { $name = "$List $($chosenView.Title)" }
    $safeName = [regex]::Replace($name, '[^\w\-]+', '-').Trim('-')
    $pdfPath = Join-Path $OutputFolder "$safeName-$(Get-Date -Format 'yyyyMMdd_HHmmss').pdf"

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Printing' $name)) -ForegroundColor Cyan

    $arguments = @{
        Library     = $List
        Path        = $pdfPath
        Orientation = $Orientation
        PaperSize   = $PaperSize
    }
    if ($chosenView) { $arguments['View'] = $chosenView.Id.ToString() }
    if ($why) { $arguments['Reason'] = $why }

    # -- How wide --------------------------------------------------------------
    if (-not $NoPrompt -and (Read-YesNo -Question (Get-LauncherString 'ListPdf.Run.Width.Question'))) {
        $step = Get-LauncherString 'ListPdf.Run.Step.Widths' $List
        $widthArguments = @{ Library = $List; Orientation = $Orientation; PaperSize = $PaperSize }
        if ($chosenView) { $widthArguments['View'] = $chosenView.Id.ToString() }
        $columns = @(Get-SpoListColumnWidth @widthArguments)

        if ($columns.Count -gt 0) {
            $widths = Read-ColumnWidth -Column $columns
            if ($widths.Count -gt 0) { $arguments['ColumnWidth'] = $widths }
        }
    }
    # One string with commas, because that is what survives pwsh -File.
    $sortColumns = @("$SortBy" -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($sortColumns.Count -gt 0) { $arguments['SortBy'] = $sortColumns }
    if ($GroupByNumber) { $arguments['GroupByNumber'] = $GroupByNumber }

    $step = Get-LauncherString 'ListPdf.Run.Step.Print' $List
    $export = Export-SpoListPdf @arguments

    # A list or a view with no rows has nothing to hand over, and a PDF that
    # says "0 rows" would only look like a result.
    if ($export.RowCount -eq 0) {
        if (Test-Path -LiteralPath $pdfPath) { Remove-Item -LiteralPath $pdfPath -Force }
        Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Empty.Title' $name) `
            -Detail @((Get-LauncherString 'ListPdf.Run.Empty.Hint'))
        exit 1
    }

    $errors = @($export.Finding | Where-Object { $_.Severity -eq 'Error' })
    if ($errors.Count -gt 0) {
        # Each finding with what it is about, the start of the value that is
        # missing or the address of the link, so it can be looked up in the list.
        $lines = @($errors | Select-Object -First 8 | ForEach-Object {
                # A finding's Detail is an object (or missing), not a hashtable.
                $about = ''
                $detail = $_.PSObject.Properties['Detail']
                if ($detail -and $detail.Value -and $detail.Value.PSObject.Properties['Value']) {
                    $value = ("$($detail.Value.Value)" -replace '\s+', ' ').Trim()
                    if ($value.Length -gt 60) { $value = $value.Substring(0, 60) + '...' }
                    $about = "  [$value]"
                }
                elseif ($detail -and $detail.Value -and $detail.Value.PSObject.Properties['Href']) {
                    $about = "  [$($detail.Value.Href)]"
                }
                "$($_.Message)$about"
            })
        if ($errors.Count -gt 8) { $lines += (Get-LauncherString 'ListPdf.Run.Unverified.More' ($errors.Count - 8)) }
        $lines += ''
        $lines += (Get-LauncherString 'ListPdf.Run.Unverified.File' $pdfPath)

        Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Unverified.Title' $errors.Count) -Detail $lines
        exit 1
    }

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.Done' $export.RowCount $export.ColumnCount $export.PageCount)) -ForegroundColor Green
    Write-Host ('  ' + $pdfPath) -ForegroundColor Green
    if (-not $export.Verified) {
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.NotFullyVerified')) -ForegroundColor Yellow
    }

    # Finished: nothing from here on may remove it.
    $finished = $pdfPath
    $pdfPath = $null
    exit (Complete-ToolExport -Path $finished)
}
catch {
    # No half-written PDF is left to be mistaken for a result.
    if ($pdfPath -and (Test-Path -LiteralPath $pdfPath)) {
        Remove-Item -LiteralPath $pdfPath -Force -ErrorAction SilentlyContinue
    }

    # The message, where it happened and the stack, because "NotFound" alone
    # does not say which request it was.
    $detail = @($_.Exception.Message, '')
    if ($step) { $detail += (Get-LauncherString 'ListPdf.Run.Failed.Step' $step) }
    $detail += (Get-LauncherString 'ListPdf.Run.Failed.Where' $_.Exception.GetType().Name)
    $detail += @($_.ScriptStackTrace -split "`r?`n" | Select-Object -First 6 | ForEach-Object { "    $_" })

    Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Failed.Title') -Detail $detail
    exit 1
}
