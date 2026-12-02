<#
    The Word output of "SharePoint list to PDF": asks for the template, makes a
    new document from it and opens that for the person to fill in, writes the
    list where the template's placeholders say, and makes the PDF. Dot-sourced
    by Invoke-ListToPdf.ps1 when that output is chosen.

    Nothing here knows what a list or a template is about: what goes where is
    written in the template itself, as placeholders.

    Uses Get-LauncherString, Write-Problem, Read-YesNo, Complete-ToolExport,
    $NoPrompt and $uploadTo of the script that dot-sources it. The work itself
    is the module's.
#>

# Asks for the template until it can be read and its placeholders fit the list.
# Returns the draft made from it, or nothing when the person gives up.
function Read-TemplateDraft {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Of,

        [string]$Address
    )

    $given = $Address
    while ($true) {
        if (-not $given) {
            if ($NoPrompt) { return }
            Write-Host ''
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Question')) -ForegroundColor Cyan
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Help')) -ForegroundColor Gray
            $given = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Prompt')))".Trim().Trim('"')
            if (-not $given) { return }
        }

        $path = $null
        try {
            $path = Save-SpoTemplate -Address $given
            return Get-SpoTemplateDraft @Of -Path $path
        }
        catch {
            if ($NoPrompt) { throw }
            Clear-O365PendingInput
            Write-Host ''
            Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Yellow
            # The template is there and something in it is wrong: say what can
            # be written into it.
            if ($path) { Show-TemplateColumn -Of $Of }
            $given = ''
        }
    }
}

# The columns of the view as a template names them, and how a block is marked.
function Show-TemplateColumn {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Of
    )

    try { $columns = @(Get-SpoViewColumn @Of) }
    catch {
        Write-Verbose "The columns could not be read: $($_.Exception.Message)"
        return
    }

    $names = @($columns | ForEach-Object { '{{' + $_.Heading + '}}' }) -join '  '
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Columns' $names)) -ForegroundColor Gray
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Template.Block')) -ForegroundColor Gray
}

# What the template does with the list, said before anything is written.
function Show-TemplatePlan {
    param(
        [Parameter(Mandatory)]
        $Draft
    )

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Plan.Title' $Draft.RowCount)) -ForegroundColor Cyan
    foreach ($block in $Draft.Block) {
        Write-Host ('    ' + (Get-LauncherString 'ListPdf.Word.Plan.Block' (@($block.Column) -join ', ')))
        if ($block.LevelBy -and $block.Level -gt 1) { Write-Host ('      ' + (Get-LauncherString 'ListPdf.Word.Plan.Levels' $block.LevelBy)) }
        if (@($block.SortBy).Count -gt 0) { Write-Host ('      ' + (Get-LauncherString 'ListPdf.Word.Plan.Sorted' (@($block.SortBy) -join ', '))) }
        if (@($block.Where).Count -gt 0) { Write-Host ('      ' + (Get-LauncherString 'ListPdf.Word.Plan.Where' (@($block.Where) -join ', '))) }
    }
    if (@($Draft.Outside).Count -gt 0) { Write-Host ('    ' + (Get-LauncherString 'ListPdf.Word.Plan.Outside' (@($Draft.Outside) -join ', '))) }
    if (@($Draft.LeftOut).Count -gt 0) { Write-Host ('    ' + (Get-LauncherString 'ListPdf.Word.Plan.LeftOut' (@($Draft.LeftOut) -join ', '))) }
    if (@($Draft.Empty).Count -gt 0) { Write-Host ('    ' + (Get-LauncherString 'ListPdf.Word.Plan.Empty' (@($Draft.Empty) -join ', '))) }
    if (@($Draft.Absent).Count -gt 0) { Write-Host ('    ' + (Get-LauncherString 'ListPdf.Word.Plan.Absent' (@($Draft.Absent) -join ', '))) -ForegroundColor Gray }
    if (@($Draft.Below).Count -gt 0) {
        Write-Host ('    ' + (Get-LauncherString 'ListPdf.Word.Plan.Below' (@($Draft.Below) -join ', '))) -ForegroundColor Yellow
        Write-Host ('    ' + (Get-LauncherString 'ListPdf.Word.Plan.Without')) -ForegroundColor Gray
    }
}

# A path for a new file in a folder: the name, or with the time when it is taken.
function Get-FreeFileName {
    param(
        [Parameter(Mandatory)]
        [string]$Folder,

        [Parameter(Mandatory)]
        [string]$Name
    )

    $path = Join-Path $Folder "$Name.docx"
    if (Test-Path -LiteralPath $path) { $path = Join-Path $Folder "$Name $(Get-Date -Format 'HHmmss').docx" }
    return $path
}

# Whether nobody has a file open, as Word has the document it shows.
function Test-FileClosed {
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    try {
        $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $stream.Dispose()
        return $true
    }
    catch {
        return $false
    }
}

# Opens a document as a double click does.
function Open-FilledDocument {
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    try { Start-Process -FilePath $Path }
    catch { Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Open' $Path)) -ForegroundColor Yellow }
}

# Opens the new document and waits until the person has filled it in, saved and
# closed it. Returns the draft made from it, or nothing when the person stops.
function Wait-FilledDocument {
    param(
        [Parameter(Mandatory)]
        [hashtable]$Of,

        [Parameter(Mandatory)]
        [string]$Path
    )

    $document = $Path
    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Title' $document)) -ForegroundColor Cyan
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Help')) -ForegroundColor Gray
    Open-FilledDocument -Path $document

    while ($true) {
        Write-Host ''
        $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Prompt')))".Trim().Trim('"')
        if ($answer -eq 'q') {
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Stopped' $document))
            return
        }
        if ($answer) {
            if ([System.IO.Path]::GetExtension($answer) -ne '.docx' -or -not (Test-Path -LiteralPath $answer -PathType Leaf)) {
                Clear-O365PendingInput
                Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.NotDocument' $answer)) -ForegroundColor Yellow
                continue
            }
            $document = (Resolve-Path -LiteralPath $answer).Path
        }

        if (-not (Test-FileClosed -Path $document)) {
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Locked' $document)) -ForegroundColor Yellow
            continue
        }

        # Read again: the list may have changed meanwhile, and so may the
        # placeholders.
        try { $draft = Get-SpoTemplateDraft @Of -Path $document }
        catch {
            Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Yellow
            Show-TemplateColumn -Of $Of
            Open-FilledDocument -Path $document
            continue
        }

        if (@($draft.Unfilled).Count -gt 0) {
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Unfilled' (@($draft.Unfilled) -join ', '))) -ForegroundColor Yellow
            if (-not (Read-YesNo -Question (Get-LauncherString 'ListPdf.Word.Fill.Continue'))) {
                Open-FilledDocument -Path $document
                continue
            }
        }

        return $draft
    }
}

# The Word output from the template to the PDF. Returns the exit code.
function Invoke-TemplateExport {
    param(
        [Parameter(Mandatory)]
        [string]$List,

        # The chosen view; none: the whole list.
        $View,

        [string]$TemplateUrl,

        [Parameter(Mandatory)]
        [string]$OutputFolder
    )

    $of = @{ Library = $List }
    $name = $List
    if ($View) {
        $of['View'] = $View.Id.ToString()
        $name = "$List $($View.Title)"
    }

    if ($NoPrompt -and -not $TemplateUrl) {
        Write-Problem -Title (Get-LauncherString 'ListPdf.Word.Template.Needed')
        return 2
    }
    $draft = Read-TemplateDraft -Of $of -Address $TemplateUrl
    if (-not $draft) {
        Write-Problem -Title (Get-LauncherString 'ListPdf.Word.Template.Cancelled')
        return 1
    }

    if ($draft.RowCount -eq 0) {
        Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Empty.Title' $name) -Detail @((Get-LauncherString 'ListPdf.Run.Empty.Hint'))
        return 1
    }
    Show-TemplatePlan -Draft $draft

    # The document to fill in stays with the person: beside the PDF, or in the
    # report folder when the PDF is uploaded. Nobody fills one in when nobody is
    # asked.
    $keep = if ($uploadTo) { Get-O365ReportFolder } else { $OutputFolder }
    $folder = $keep
    if ($NoPrompt) { $folder = Join-Path ([System.IO.Path]::GetTempPath()) "o365tools-document-$([guid]::NewGuid().ToString('N'))" }
    $title = "$([System.IO.Path]::GetFileNameWithoutExtension($draft.Path)) $(Get-Date -Format 'yyyy-MM-dd')"
    $document = New-SpoTemplateDocument -TemplatePath $draft.Path -Path (Get-FreeFileName -Folder $folder -Name $title)

    if ($NoPrompt) { $draft = Get-SpoTemplateDraft @of -Path $document }
    else {
        $draft = Wait-FilledDocument -Of $of -Path $document
        if (-not $draft) { return 1 }
    }

    $titles = @{}
    if (-not $NoPrompt -and @($draft.Parent).Count -gt 0) {
        Write-Host ''
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Parent.Intro')) -ForegroundColor Cyan
        foreach ($number in $draft.Parent) {
            $typed = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Parent.Prompt' $number)))".Trim()
            if ($typed) { $titles[$number] = $typed }
        }
    }

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Writing')) -ForegroundColor Cyan

    # The module says its warnings itself.
    $export = Export-SpoTemplateDocument -Draft $draft -Folder $OutputFolder -ParentTitle $titles -KeepDocument
    if ($NoPrompt) { Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction SilentlyContinue }

    # An upload removes the folder the PDF was made in.
    $filled = $export.DocumentPath
    if ($uploadTo -and $filled) {
        $target = Get-FreeFileName -Folder $keep -Name ([System.IO.Path]::GetFileNameWithoutExtension($filled))
        $null = New-Item -ItemType Directory -Path $keep -Force
        Move-Item -LiteralPath $filled -Destination $target
        $filled = $target
    }

    $errors = @($export.Finding | Where-Object { $_.Severity -eq 'Error' })
    if ($errors.Count -gt 0) {
        # With the start of the value, so it can be looked up in the list.
        $lines = @($errors | Select-Object -First 8 | ForEach-Object {
                $about = ''
                $detail = $_.PSObject.Properties['Detail']
                if ($detail -and $detail.Value -and $detail.Value.PSObject.Properties['Value']) {
                    $value = ("$($detail.Value.Value)" -replace '\s+', ' ').Trim()
                    if ($value.Length -gt 60) { $value = $value.Substring(0, 60) + '...' }
                    $about = "  [$value]"
                }
                "$($_.Message)$about"
            })
        if ($errors.Count -gt 8) { $lines += (Get-LauncherString 'ListPdf.Run.Unverified.More' ($errors.Count - 8)) }
        $lines += ''
        $lines += (Get-LauncherString 'ListPdf.Run.Unverified.File' $export.Path)
        Write-Problem -Title (Get-LauncherString 'ListPdf.Run.Unverified.Title' $errors.Count) -Detail $lines
        return 1
    }

    Write-Host ''
    Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Done' $export.RowCount $export.PageCount)) -ForegroundColor Green
    Write-Host ('  ' + $export.Path) -ForegroundColor Green
    if ($filled) { Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Filled.Kept' $filled)) -ForegroundColor Gray }
    if (-not $export.Verified) {
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Run.NotFullyVerified')) -ForegroundColor Yellow
    }

    return (Complete-ToolExport -Path $export.Path)
}
