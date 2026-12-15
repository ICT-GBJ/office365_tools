<#
    The Word output of "SharePoint list to PDF": asks for the template, makes a
    new document from it and opens that for the person to fill in, writes the
    list where the template's placeholders say, and makes the PDF. Dot-sourced
    by Invoke-ListToPdf.ps1 when that output is chosen.

    Nothing here knows what a list or a template is about: what goes where is
    written in the template itself, as placeholders.

    Uses Get-LauncherString, Write-Problem, Read-Choice, Read-YesNo,
    Complete-ToolExport, $NoPrompt and $uploadTo of the script that dot-sources it. The work itself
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
            $draft = Get-SpoTemplateDraft @Of -Path $path
            # What the person gave, which names the template for good: the copy
            # is made anew at every run.
            $draft | Add-Member -NotePropertyName Address -NotePropertyValue $given -Force
            return $draft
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

# -- The fields of the template ------------------------------------------------
#
# What a person types into a template, such as the number and the date of a meeting,
# is mostly the same every time. Where each field gets its text is said once and
# kept in a small file for that template, in the person's own folder.

# The file the answers for the fields of one template are kept in: one for each
# template, named by the address the person gave for it.
function Get-TemplateFieldFile {
    param(
        [Parameter(Mandatory)]
        [string]$Address,

        # The template as it was saved, for the name of the file.
        [Parameter(Mandatory)]
        [string]$Template
    )

    $key = $Address.Trim().Trim('"')
    $uri = $null
    if ([uri]::TryCreate($key, [System.UriKind]::Absolute, [ref]$uri) -and $uri.Scheme -eq 'https') {
        # The file itself; any other address says which file in its query.
        $path = [uri]::UnescapeDataString($uri.AbsolutePath)
        if ($path -match '\.(dotx|docx)$') { $key = "$($uri.Host)$path" } else { $key = $uri.AbsoluteUri }
    }
    elseif (Test-Path -LiteralPath $key -PathType Leaf) {
        $key = (Resolve-Path -LiteralPath $key).Path
    }
    $key = $key.ToLowerInvariant()

    $bytes = [System.Security.Cryptography.SHA256]::HashData([System.Text.Encoding]::UTF8.GetBytes($key))
    $hash = [System.BitConverter]::ToString($bytes).Replace('-', '').Substring(0, 12).ToLowerInvariant()
    $name = [System.IO.Path]::GetFileNameWithoutExtension($Template) -replace '[^\p{L}\p{Nd} _.-]', ''
    if (-not $name) { $name = 'template' }
    return (Join-Path (Join-Path (Get-O365SettingsFolder) 'fields') "$name-$hash.json")
}

# The answers kept in a file, or nothing when there is none or it cannot be read.
function Read-TemplateFieldMap {
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return }

    try {
        $map = Get-Content -LiteralPath $Path -Raw -Encoding utf8 | ConvertFrom-Json -AsHashtable
        if ($map -isnot [hashtable] -or $map['fields'] -isnot [hashtable]) { throw 'fields' }
        return $map
    }
    catch {
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Unreadable' $Path)) -ForegroundColor Yellow
        return
    }
}

function Save-TemplateFieldMap {
    param(
        [Parameter(Mandatory)]
        [string]$Path,

        [Parameter(Mandatory)]
        [hashtable]$Map
    )

    $file = [ordered]@{
        template = "$($Map['template'])"
        fields   = $Map['fields']
    }
    $null = New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force
    $file | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $Path -Encoding utf8
}

# What one field is to say, asked for: a column of the list, a fixed text, a
# question at every run, or what the template has.
function Read-TemplateFieldChoice {
    param(
        [Parameter(Mandatory)]
        $Field,

        [Parameter(Mandatory)]
        $Draft
    )

    $now = ("$($Field.Text)" -replace '\s+', ' ').Trim()
    if ($now.Length -gt 40) { $now = $now.Substring(0, 37) + '...' }
    $kinds = @(
        (Get-LauncherString 'ListPdf.Word.Fields.Kind.Column'),
        (Get-LauncherString 'ListPdf.Word.Fields.Kind.Text'),
        (Get-LauncherString 'ListPdf.Word.Fields.Kind.Ask'),
        (Get-LauncherString 'ListPdf.Word.Fields.Kind.None')
    )
    $chosen = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Fields.Question' $Field.Name $now) -Option $kinds -Default 2

    if ($chosen -eq 0) {
        $columns = @($Draft.Field | Where-Object { $_.InView })
        if ($columns.Count -eq 0) { return @{ source = 'none' } }
        $at = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Fields.Column') -Option @($columns | ForEach-Object { $_.Heading }) -Default 0
        $entry = @{ source = 'column'; column = $columns[$at].Name; heading = $columns[$at].Heading }
        Write-Host ''
        $after = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.After')))".Trim()
        if ($after) { $entry['after'] = $after }
        return $entry
    }
    if ($chosen -eq 1) {
        Write-Host ''
        return @{ source = 'text'; text = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Text')))".Trim() }
    }
    if ($chosen -eq 2) {
        Write-Host ''
        $entry = @{ source = 'ask'; last = '' }
        $format = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Format')))".Trim()
        if ($format) { $entry['format'] = $format }
        return $entry
    }
    return @{ source = 'none' }
}

# The text of a field, as a line for each name where the field has several, each
# with the mark the lines of the template start with.
function ConvertTo-TemplateFieldText {
    param(
        [Parameter(Mandatory)]
        $Field,

        [AllowEmptyString()]
        [string]$Text
    )

    if ("$($Field.Text)" -notmatch "`n") { return $Text }

    $mark = "$($Field.Mark)"
    $lines = @($Text -split '[;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    return (@($lines | ForEach-Object { if ($mark -and -not $_.StartsWith($mark.Trim())) { "$mark$_" } else { $_ } }) -join "`n")
}

# What the person says at a question that is asked at every run, with what was said
# last offered. Nothing when there is no answer and nothing was said before.
function Read-TemplateFieldAnswer {
    param(
        [Parameter(Mandatory)]
        $Field,

        [Parameter(Mandatory)]
        [hashtable]$Entry
    )

    $last = "$($Entry['last'])"
    $format = "$($Entry['format'])"
    $several = "$($Field.Text)" -match "`n"

    while ($true) {
        $typed = $last
        if (-not $NoPrompt) {
            $hint = if ($several) { ' (' + (Get-LauncherString 'ListPdf.Word.Fields.Names') + ')' } else { '' }
            Write-Host ''
            $answer = "$(Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Ask' $Field.Name $last $hint)))".Trim()
            if ($answer) { $typed = $answer }
        }
        if (-not $typed) { return }

        if (-not $format) { return [pscustomobject]@{ Typed = $typed; Text = $typed } }

        $date = [datetime]::MinValue
        if ([datetime]::TryParse($typed, [cultureinfo]::CurrentCulture, [System.Globalization.DateTimeStyles]::None, [ref]$date)) {
            return [pscustomobject]@{ Typed = $typed; Text = $date.ToString($format, [cultureinfo]::CurrentCulture) }
        }
        if ($NoPrompt) { return }
        Clear-O365PendingInput
        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.NotDate' $typed)) -ForegroundColor Yellow
        $last = ''
    }
}

# The files kept before for other templates, best fit first, with how many of the
# fields of this template each has.
function Get-TemplateFieldKept {
    param(
        [Parameter(Mandatory)]
        [object[]]$Field,

        # The file of this template, which is not one of them.
        [string]$Except
    )

    $folder = Join-Path (Get-O365SettingsFolder) 'fields'
    $found = foreach ($file in @(Get-ChildItem -LiteralPath $folder -Filter '*.json' -ErrorAction SilentlyContinue)) {
        if ($file.FullName -eq $Except) { continue }
        try { $map = Get-Content -LiteralPath $file.FullName -Raw -Encoding utf8 | ConvertFrom-Json -AsHashtable }
        catch { continue }
        if ($map -isnot [hashtable] -or $map['fields'] -isnot [hashtable]) { continue }

        $match = @($Field | Where-Object { $map['fields'].Contains($_.Name) }).Count
        if ($match -gt 0) {
            [pscustomobject]@{ File = $file; Map = $map; Match = $match; Template = "$($map['template'])" }
        }
    }

    return @($found | Sort-Object @{ Expression = 'Match'; Descending = $true }, @{ Expression = { $_.File.LastWriteTime }; Descending = $true })
}

# The text for each field of the template, from the file for that template: made
# the first time, with a question for each field, and used as it is after.
# Returns Value (field to text) and Complete, which is whether nothing is left to
# type into the document by hand.
function Resolve-TemplateField {
    param(
        [Parameter(Mandatory)]
        $Draft
    )

    $none = [pscustomobject]@{ Value = @{}; Complete = $false }
    $fields = @(Get-SpoTemplateField -Path $Draft.Path)
    if ($fields.Count -eq 0) { return $none }

    $address = if ($Draft.PSObject.Properties['Address'] -and $Draft.Address) { $Draft.Address } else { $Draft.Path }
    $file = Get-TemplateFieldFile -Address $address -Template $Draft.Path
    $map = Read-TemplateFieldMap -Path $file

    $made = $false
    if (-not $map) {
        # A file kept for another copy of the template, which was moved, renamed or
        # made anew, is looked for in the folder. One that has every field of this
        # template is used, and the person is told. Else the files that have some
        # are offered.
        $kept = @(Get-TemplateFieldKept -Field $fields -Except $file)
        $whole = @($kept | Where-Object { $_.Match -eq $fields.Count })
        $chosen = $null
        if ($whole.Count -eq 1 -or ($NoPrompt -and $whole.Count -gt 1)) { $chosen = $whole[0] }
        elseif ($NoPrompt) { return $none }
        elseif ($kept.Count -gt 0) {
            Write-Host ''
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Found' $fields.Count)) -ForegroundColor Cyan
            $options = @($kept | ForEach-Object {
                    Get-LauncherString 'ListPdf.Word.Fields.Kept.Option' $_.File.Name $_.Match $fields.Count $_.Template
                }) + @(Get-LauncherString 'ListPdf.Word.Fields.Kept.None')
            $at = Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Fields.Kept.Question') -Option $options -Default 0
            if ($at -lt $kept.Count) { $chosen = $kept[$at] }
        }

        if ($chosen) {
            $map = [ordered]@{ template = "$address"; fields = [ordered]@{} }
            foreach ($field in $fields) {
                if ($chosen.Map['fields'].Contains($field.Name)) { $map['fields'][$field.Name] = $chosen.Map['fields'][$field.Name] }
            }
            $made = $true
            Write-Host ''
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Used' $chosen.File.FullName $chosen.Match $fields.Count $chosen.Template)) -ForegroundColor Green
        }
        else {
            Write-Host ''
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Intro' $fields.Count)) -ForegroundColor Cyan
            $ways = @('here', 'file', 'later')
            $labels = @{
                here  = (Get-LauncherString 'ListPdf.Word.Fields.How.Here')
                file  = (Get-LauncherString 'ListPdf.Word.Fields.How.File')
                later = (Get-LauncherString 'ListPdf.Word.Fields.How.Later')
            }
            $how = $ways[(Read-Choice -Question (Get-LauncherString 'ListPdf.Word.Fields.How') -Default 0 -Option @($ways | ForEach-Object { $labels[$_] }))]
            if ($how -eq 'later') { return $none }

            $map = [ordered]@{ template = "$address"; fields = [ordered]@{} }
            $made = $true
        }

        if ($chosen) { $how = 'kept' }
        if ($how -eq 'file') {
            foreach ($field in $fields) {
                # Every key is there, so that it is seen where a text goes.
                $map['fields'][$field.Name] = [ordered]@{ source = 'none'; text = ''; column = ''; after = ''; format = '' }
            }
            Save-TemplateFieldMap -Path $file -Map $map
            $made = $false
            while ($true) {
                Write-Host ''
                Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Edit' $file)) -ForegroundColor Cyan
                try { Start-Process -FilePath 'notepad.exe' -ArgumentList "`"$file`"" }
                catch { Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fill.Open' $file)) -ForegroundColor Yellow }
                $null = Read-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Edited'))
                $read = Read-TemplateFieldMap -Path $file
                if ($read) { $map = $read; break }
            }
        }
    }

    # What the template has and the file has not: a field it has got since, or one
    # the file kept for another copy does not know. Each is asked for.
    $asked = $false
    foreach ($field in $fields) {
        if ($map['fields'].Contains($field.Name)) { continue }
        $map['fields'][$field.Name] = if ($NoPrompt) { @{ source = 'none' } } else { Read-TemplateFieldChoice -Field $field -Draft $Draft }
        $asked = $true
    }
    if ($made -or $asked) { Save-TemplateFieldMap -Path $file -Map $map }
    if ($made) { Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Saved' $file)) -ForegroundColor Gray }

    $value = @{}
    $complete = $true
    $changed = $false
    $moved = @()
    foreach ($field in $fields) {
        $entry = $map['fields'][$field.Name]
        $text = $null
        $source = ''
        if ($entry -is [System.Collections.IDictionary]) {
            $source = "$($entry['source'])".Trim()
            if ($source -in 'column', 'text', 'ask', 'none') { $source = $source.ToLowerInvariant() }
            elseif (-not $source -and $entry.Contains('text') -and "$($entry['text'])") { $source = 'text' }
            elseif (-not $source -and $entry.Contains('column') -and "$($entry['column'])") { $source = 'column' }
            elseif ($source) {
                # The text stands where the source goes: it is what was meant.
                $entry = @{ source = 'text'; text = $source }
                $map['fields'][$field.Name] = $entry
                $moved += $field.Name
                $source = 'text'
                $changed = $true
            }
        }

        if ($source -eq 'text') { $text = ConvertTo-TemplateFieldText -Field $field -Text "$($entry['text'])" }
        elseif ($source -eq 'column') {
            try {
                $found = Get-SpoTemplateFieldValue -Draft $Draft -Column "$($entry['column'])" -After "$($entry['after'])"
                if ($null -ne $found.Value) {
                    $text = ConvertTo-TemplateFieldText -Field $field -Text $found.Value
                    if (@($found.Other).Count -gt 0) {
                        Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Several' $field.Name $found.Value (@($found.Other) -join ', '))) -ForegroundColor Yellow
                    }
                }
            }
            catch { Write-Host ('  ' + $_.Exception.Message) -ForegroundColor Yellow }
        }
        elseif ($source -eq 'ask') {
            $answer = Read-TemplateFieldAnswer -Field $field -Entry $entry
            if ($answer) {
                $text = ConvertTo-TemplateFieldText -Field $field -Text $answer.Text
                if ("$($entry['last'])" -ne $answer.Typed) { $entry['last'] = $answer.Typed; $changed = $true }
            }
        }

        if ($null -ne $text) { $value[$field.Name] = $text } else { $complete = $false }
    }
    if ($changed) { Save-TemplateFieldMap -Path $file -Map $map }
    if ($moved.Count -gt 0) { Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Moved' ($moved -join ', '))) -ForegroundColor Yellow }

    return [pscustomobject]@{ Value = $value; Complete = $complete }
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
    $fields = Resolve-TemplateField -Draft $draft
    $document = New-SpoTemplateDocument -TemplatePath $draft.Path -Path (Get-FreeFileName -Folder $folder -Name $title) -Field $fields.Value

    if ($NoPrompt -or $fields.Complete) {
        if ($fields.Complete -and -not $NoPrompt) {
            Write-Host ''
            Write-Host ('  ' + (Get-LauncherString 'ListPdf.Word.Fields.Complete')) -ForegroundColor Green
        }
        $draft = Get-SpoTemplateDraft @of -Path $document
    }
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
        $lines = @(
            if (@($errors | Where-Object { $_.RuleId -eq 'Word.NotWritten' }).Count -gt 0) { (Get-LauncherString 'ListPdf.Run.NotWritten.Intro') }
            $errors | Select-Object -First 8 | ForEach-Object {
                $about = ''
                $address = ''
                $detail = $_.PSObject.Properties['Detail']
                if ($detail -and $detail.Value) {
                    $given = $detail.Value
                    $urlOf = $given.PSObject.Properties['Url']
                    if ($given -is [System.Collections.IDictionary]) { if ($given.Contains('Url')) { $address = "$($given['Url'])" } }
                    elseif ($urlOf) { $address = "$($urlOf.Value)" }

                    # A value not written says what it is in its message already.
                    if ($_.RuleId -ne 'Word.NotWritten' -and $given.PSObject.Properties['Value']) {
                        $value = ("$($given.Value)" -replace '\s+', ' ').Trim()
                        if ($value.Length -gt 60) { $value = $value.Substring(0, 60) + '...' }
                        $about = "  [$value]"
                    }
                }
                "$($_.Message)$about"
                if ($address) { '    ' + (Get-LauncherString 'ListPdf.Run.NotWritten.Item' $address) }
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
