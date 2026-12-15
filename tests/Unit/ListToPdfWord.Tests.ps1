<#
    The Word output of "SharePoint list to PDF": the template, the new document
    the person fills in, and the list written into it.

    The script runs as a person runs it, with its answers typed in. SharePoint
    and Word are stood in for; the files are built by WordTemplate.Stubs.ps1 and
    everything between is the real thing. What a person does in Word is done by
    the stand-in for opening the document.
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSAvoidGlobalVars', '',
    Justification = 'A mock body runs in Pester''s own scope; what it shares with the test is global and removed afterwards.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSReviewUnusedParameter', '',
    Justification = 'The stand-ins declare the parameters the mocks are asked about.')]
param()

BeforeAll {
    $script:RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
    $script:Tool = Join-Path $script:RepoRoot 'packaging/ListToPdf/Invoke-ListToPdf.ps1'
    Import-Module (Join-Path $script:RepoRoot 'src/Office365Tools/Office365Tools.psd1') -Force
    Set-O365Language -Language en -SessionOnly
    . (Join-Path $PSScriptRoot 'WordTemplate.Stubs.ps1')

    $script:Folder = Join-Path ([System.IO.Path]::GetTempPath()) "o365-toolword-$([guid]::NewGuid().ToString('N'))"
    New-Item -Path $script:Folder -ItemType Directory -Force | Out-Null

    # A template with the lines given between the block's markers.
    function New-ToolTemplate {
        [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
            'PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Writes a test file into a temporary folder.')]
        param([string]$Name = 'Minutes', [string[]]$Before = @(), [string]$Value = '{{Notes}}')

        $body = @($Before) + @(
            Get-TestParagraph 'Opening' 'Head1'
            Get-TestParagraph '{{#each row; level from Item no.}}' 'Note'
            Get-TestParagraph '{{Subject}}' 'Head1'
            Get-TestParagraph '{{Subject}}' 'Head2'
            Get-TestParagraph $Value 'Note'
            Get-TestParagraph '{{/each}}' 'Note'
        )
        New-TestWordFile -Path (Join-Path $script:Folder "$Name.dotx") -Body $body
    }

    # A template with fields that have a title, each with the text it says in the
    # template, such as the place and the names present.
    function New-FieldTemplate {
        [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
            'PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Writes a test file into a temporary folder.')]
        param([string]$Name, [string[]]$Field)

        $says = @{ Present = '- [NAME]{br}- [NAME]'; Chair = 'CHAIR' }
        $lines = foreach ($one in $Field) {
            $text = if ($says.ContainsKey($one)) { $says[$one] } else { $one.ToUpperInvariant() }
            "<w:p>$(Get-TestControl $one (Get-TestRun $text) '<w:text/>')</w:p>"
        }
        New-ToolTemplate -Name $Name -Before @($lines)
    }

    # The PnP command that says where a list shows one of its items, to be mocked.
    Set-Item -Path 'function:global:Get-PnPProperty' -Value { param($ClientObject, $Property, $ErrorAction) }

    $script:Template = New-ToolTemplate
    $script:Today = Get-Date -Format 'yyyy-MM-dd'
    # A control Word still shows the hint of.
    $script:Empty = "<w:p>$(Get-TestControl 'Place' (Get-TestRun 'Click to enter') '<w:showingPlcHdr/><w:text/>')</w:p>"

    # The person's own folders, never the real ones.
    $script:Saved = @{ Settings = $env:O365_SETTINGS_FOLDER; Reports = $env:O365_REPORT_FOLDER }
    $env:O365_SETTINGS_FOLDER = Join-Path $script:Folder 'own'
    $env:O365_REPORT_FOLDER = Join-Path $script:Folder 'reports'
    $script:Out = Join-Path $script:Folder 'out'

    $global:ToolWordView = [pscustomobject]@{ Title = 'Current'; Id = [guid]::NewGuid(); DefaultView = $true }

    function Invoke-Tool {
        param(
            [hashtable]$Arguments = @{},
            [string[]]$Answer = @()
        )

        foreach ($item in $Answer) { $global:ToolWordAnswers.Enqueue($item) }
        $global:LASTEXITCODE = $null

        $all = @{
            SiteUrl      = 'https://contoso.sharepoint.com/sites/team'
            ClientId     = '00000000-0000-0000-0000-000000000000'
            OutputFolder = $script:Out
            Language     = 'en'
            List         = 'Duties'
            View         = 'Current'
            Format       = 'Word'
            TemplateUrl  = $script:Template
        }
        foreach ($key in $Arguments.Keys) { $all[$key] = $Arguments[$key] }

        & $script:Tool @all
        $global:LASTEXITCODE
    }

    function Get-ToolSaid { $global:ToolWordSaid -join "`n" }
}

AfterAll {
    $env:O365_SETTINGS_FOLDER = $script:Saved.Settings
    $env:O365_REPORT_FOLDER = $script:Saved.Reports
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -Path 'function:global:Get-PnPProperty' -ErrorAction SilentlyContinue
    Remove-Variable -Name ToolWordAnswers, ToolWordSaid, ToolWordView, ToolWordOpened, ToolWordInWord, ToolWordLock, ToolWordCells -Scope Global -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

Describe 'The tool, filling a Word template' {

    BeforeEach {
        Remove-Item -LiteralPath $script:Out, $env:O365_REPORT_FOLDER, (Join-Path $env:O365_SETTINGS_FOLDER 'fields') -Recurse -Force -ErrorAction SilentlyContinue

        $global:ToolWordAnswers = [System.Collections.Generic.Queue[string]]::new()
        $global:ToolWordSaid = [System.Collections.Generic.List[string]]::new()
        $global:ToolWordOpened = [System.Collections.Generic.List[string]]::new()
        # What the person does in Word, one entry for each time it opens: a file
        # saved over the document.
        $global:ToolWordInWord = [System.Collections.Generic.Queue[string]]::new()
        $global:ToolWordLock = $null
        $global:ToolWordCells = @()

        Mock Write-Host { $global:ToolWordSaid.Add([string]$Object) }
        Mock Read-Host {
            $answer = if ($global:ToolWordAnswers.Count -gt 0) { $global:ToolWordAnswers.Dequeue() } else { '' }
            if ($answer -ne '<close>') { return $answer }
            $global:ToolWordLock.Dispose()
            return ''
        }
        Mock Start-Process {
            if ($FilePath -notlike '*.docx') { return }
            $global:ToolWordOpened.Add($FilePath)
            if ($global:ToolWordInWord.Count -eq 0) { return }
            $done = $global:ToolWordInWord.Dequeue()
            if ($done -eq '<keep open>') {
                $global:ToolWordLock = [System.IO.File]::Open($FilePath, 'Open', 'ReadWrite', 'None')
            }
            else { Copy-Item -LiteralPath $done -Destination $FilePath -Force }
        }
        Mock Connect-O365 { }
        Mock Get-SpoListView { $global:ToolWordView }
        Mock -ModuleName Office365Tools Resolve-SpoListSelection {
            [pscustomobject]@{
                List = [pscustomobject]@{ Title = 'Duties' }; ViewTitle = 'Current'; ViewQuery = ''
                Column = @('Nr', 'Title', 'Notes', 'Day'); Header = @{ Nr = 'Item no.'; Title = 'Subject' }; RichText = @()
            }
        }
        Mock -ModuleName Office365Tools Read-SpoListRow {
            [pscustomobject]@{ Nr = '3.1'; Title = 'Invoice'; Notes = 'paid'; Day = '19 November' }
            [pscustomobject]@{ Nr = '2'; Title = 'Party'; Notes = 'open'; Day = '19 November' }
        }
        Mock -ModuleName Office365Tools Write-O365Log {}
        Mock -ModuleName Office365Tools Convert-SpoWordToPdf { Set-Content -LiteralPath $PdfPath -Value 'pdf' }
        Mock -ModuleName Office365Tools Test-SpoPdfContent { $global:ToolWordCells = @($Cell) }
        Mock -ModuleName Office365Tools ConvertFrom-SpoPdfText { [pscustomobject]@{ PageCount = 1 } }
    }

    It 'makes a document from the template, opens it, writes the list when it is saved and makes the PDF' {
        # Enter when the document is saved, then the title of item 3.
        Invoke-Tool -Answer '', 'Finance' | Should -Be 0

        $global:ToolWordAnswers.Count | Should -Be 0
        $document = Join-Path $script:Out "Minutes $($script:Today).docx"
        $global:ToolWordOpened | Should -Be @($document)
        Join-Path $script:Out "Minutes $($script:Today).pdf" | Should -Exist

        # The document to fill in keeps its placeholders; the filled one holds
        # the list.
        Get-TestWordParagraph -Path $document | Should -Contain 'Head1|{{Subject}}'
        Get-TestWordParagraph -Path (Join-Path $script:Out "Minutes $($script:Today) (filled).docx") | Should -Be @(
            'Head1|Opening'
            'Head1|Party', 'Note|open', 'Note|Day: 19 November'
            'Head1|Finance'
            'Head2|Invoice', 'Note|paid', 'Note|Day: 19 November'
        )
        foreach ($value in '3.1', 'Invoice', 'paid', '2', 'Party', 'open', '19 November') {
            $global:ToolWordCells.Text | Should -Contain $value
        }
    }

    It 'says beforehand what the template does with the list' {
        Invoke-Tool -Answer '', '' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*does with the 2 row(s)*Repeated for each row: Subject, Notes*follow the numbers in "Item no."*written below each item: Day*{{#without Column}}*Your new document:*'
    }

    It 'keeps what the person typed into the document' {
        $typed = New-ToolTemplate -Name 'typed' -Before (Get-TestParagraph 'Chaired by Sam')
        $global:ToolWordInWord.Enqueue($typed)

        Invoke-Tool -Answer '', '' | Should -Be 0

        Get-TestWordParagraph -Path (Join-Path $script:Out "Minutes $($script:Today) (filled).docx") | Should -Contain 'Normal|Chaired by Sam'
    }

    It 'waits while the document is still open' {
        $global:ToolWordInWord.Enqueue('<keep open>')

        Invoke-Tool -Answer '', '<close>', '' | Should -Be 0

        @($global:ToolWordSaid | Where-Object { $_ -like '*still open*' }).Count | Should -Be 1
    }

    It 'stops on q, and keeps the document' {
        Invoke-Tool -Answer 'q' | Should -Be 1

        Join-Path $script:Out "Minutes $($script:Today).docx" | Should -Exist
        @(Get-ChildItem -LiteralPath $script:Out -Filter '*.pdf') | Should -BeNullOrEmpty
    }

    It 'takes the document saved under another name' {
        $elsewhere = Join-Path $script:Folder 'Elsewhere.docx'
        Copy-Item -LiteralPath (New-ToolTemplate -Name 'other') -Destination $elsewhere -Force

        Invoke-Tool -Answer 'C:\nowhere.docx', $elsewhere, '' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*no Word document*nowhere.docx*'
        Join-Path $script:Out 'Elsewhere.pdf' | Should -Exist
    }

    It 'opens the document again for fields left empty, until they are filled in' {
        $unfilled = New-ToolTemplate -Name 'fields' -Before $script:Empty
        $global:ToolWordInWord.Enqueue($unfilled)
        $global:ToolWordInWord.Enqueue($script:Template)

        # Not now for the fields, Enter, no to going on, Enter again, the title.
        Invoke-Tool -Arguments @{ TemplateUrl = $unfilled } -Answer '3', '', 'n', '', '' | Should -Be 0

        $global:ToolWordOpened.Count | Should -Be 2
        Get-ToolSaid | Should -BeLike '*not filled in yet: Place*'
    }


    # -- The fields of a template ------------------------------------------------

    It 'asks once where each field gets its text, keeps the answers and writes them into the document' {
        $fields = New-FieldTemplate -Name 'Fields' -Field 'Number', 'Place', 'Date', 'Present', 'Chair'

        # Decide here; the number from the column Day, after "19"; a fixed place; the
        # date and the names asked at every run, the date as a form; the chair left.
        # Then the answers to the two questions, the document saved, the title of 3.
        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '', '1', '4', '19', '2', 'Town hall', '3', 'dd.MM.yyyy', '3', '', '4',
        '2026-11-26', 'Pat; Alex', '', 'Finance' | Should -Be 0

        $map = Get-Content -LiteralPath (Get-ChildItem -LiteralPath (Join-Path $env:O365_SETTINGS_FOLDER 'fields') -Filter '*.json').FullName -Raw | ConvertFrom-Json
        $map.fields.Number.column | Should -Be 'Day'
        $map.fields.Number.after | Should -Be '19'
        $map.fields.Place.text | Should -Be 'Town hall'
        $map.fields.Date.format | Should -Be 'dd.MM.yyyy'
        $map.fields.Date.last | Should -Be '2026-11-26'
        $map.fields.Present.last | Should -Be 'Pat; Alex'
        $map.fields.Chair.source | Should -Be 'none'
        $map.PSObject.Properties.Name | Should -Be @('template', 'fields')

        $document = Join-Path $script:Out "Fields $($script:Today).docx"
        $said = @(Get-SpoTemplateField -Path $document | ForEach-Object { "$($_.Name)=$($_.Text -replace "`n", '/')" })
        $said | Should -Be @('Number=November', 'Place=Town hall', 'Date=26.11.2026', 'Present=- Pat/- Alex', 'Chair=CHAIR')
        Get-ToolSaid | Should -BeLike '*Kept in*fields*'
    }

    It 'uses the answers without asking the next time, and asks only what is to be asked at every run' {
        $fields = New-FieldTemplate -Name 'Again' -Field 'Place', 'Date', 'Chair'
        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '', '2', 'Town hall', '3', 'dd.MM.yyyy', '4', '2026-11-26', '', 'Finance' | Should -Be 0
        $global:ToolWordSaid.Clear()

        # Enter takes the last date; nothing else is asked but the save and the title.
        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '', '', 'Finance' | Should -Be 0

        Get-ToolSaid | Should -Not -BeLike '*where does its text come from*'
        $global:ToolWordAnswers.Count | Should -Be 0
        $fresh = @(Get-ChildItem -LiteralPath $script:Out -Filter 'Again*.docx' | Where-Object Name -NotLike '*filled*' | Sort-Object LastWriteTime)[-1]
        @(Get-SpoTemplateField -Path $fresh.FullName | ForEach-Object { "$($_.Name)=$($_.Text)" }) | Should -Be @('Place=Town hall', 'Date=26.11.2026', 'Chair=CHAIR')
    }

    It 'does not open Word when every field is filled' {
        $fields = New-FieldTemplate -Name 'Whole' -Field 'Place', 'Present'

        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '', '2', 'Town hall', '3', '', 'Pat; Alex', 'Finance' | Should -Be 0

        $global:ToolWordOpened.Count | Should -Be 0
        Get-ToolSaid | Should -BeLike '*Every field is filled in*'
        Join-Path $script:Out "Whole $($script:Today).pdf" | Should -Exist
        @(Get-SpoTemplateField -Path (Join-Path $script:Out "Whole $($script:Today).docx") | ForEach-Object { $_.Text -replace "`n", '/' }) | Should -Be @('Town hall', '- Pat/- Alex')
    }

    It 'asks nothing when nobody is asked, uses what is kept, and keeps the last answer for the questions' {
        $fields = New-FieldTemplate -Name 'Quiet' -Field 'Place', 'Present'
        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '', '2', 'Town hall', '3', '', 'Pat; Alex', 'Finance' | Should -Be 0

        Invoke-Tool -Arguments @{ TemplateUrl = $fields; NoPrompt = $true } | Should -Be 0

        $files = @(Get-ChildItem -LiteralPath $script:Out -Filter 'Quiet*filled*.docx' | Sort-Object LastWriteTime)
        @(Get-SpoTemplateField -Path $files[-1].FullName | ForEach-Object { $_.Text -replace "`n", '/' }) | Should -Be @('Town hall', '- Pat/- Alex')
    }

    It 'leaves the fields to Word where nothing is asked and nothing is kept' {
        $fields = New-FieldTemplate -Name 'Nothing' -Field 'Place'

        Invoke-Tool -Arguments @{ TemplateUrl = $fields; NoPrompt = $true } | Should -Be 0

        @(Get-ChildItem -LiteralPath (Join-Path $env:O365_SETTINGS_FOLDER 'fields') -ErrorAction SilentlyContinue) | Should -BeNullOrEmpty
    }

    It 'asks again next time after "not now", and makes no file' {
        $fields = New-FieldTemplate -Name 'Later' -Field 'Place'

        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '3', '', 'Finance' | Should -Be 0

        @(Get-ChildItem -LiteralPath (Join-Path $env:O365_SETTINGS_FOLDER 'fields') -ErrorAction SilentlyContinue) | Should -BeNullOrEmpty
        $global:ToolWordOpened.Count | Should -Be 1
    }

    It 'finds a file kept for another copy of the template that has every field, uses it and says so' {
        $first = New-FieldTemplate -Name 'Original' -Field 'Place', 'Present'
        Invoke-Tool -Arguments @{ TemplateUrl = $first } -Answer '', '2', 'Town hall', '3', '', 'Pat; Alex', 'Finance' | Should -Be 0
        $copy = New-FieldTemplate -Name 'Copy' -Field 'Place', 'Present'
        $global:ToolWordSaid.Clear()

        # Nothing is asked of the fields but the names, which are asked at every run.
        Invoke-Tool -Arguments @{ TemplateUrl = $copy } -Answer 'Alex', 'Finance' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*Found and used a file kept before*Original*2 of 2 fields*'
        Get-ToolSaid | Should -Not -BeLike '*where does its text come from*'
        Get-ToolSaid | Should -Not -BeLike '*How shall the fields be filled in*'
        @(Get-ChildItem -LiteralPath (Join-Path $env:O365_SETTINGS_FOLDER 'fields') -Filter '*.json').Count | Should -Be 2
        $files = @(Get-ChildItem -LiteralPath $script:Out -Filter 'Copy*filled*.docx' | Sort-Object LastWriteTime)
        @(Get-SpoTemplateField -Path $files[-1].FullName | ForEach-Object { $_.Text -replace "`n", '/' }) | Should -Be @('Town hall', '- Alex')

        # The copy has a file of its own now, and is not looked for again.
        $global:ToolWordSaid.Clear()
        Invoke-Tool -Arguments @{ TemplateUrl = $copy } -Answer '', 'Finance' | Should -Be 0
        Get-ToolSaid | Should -Not -BeLike '*Found and used*'
    }

    It 'uses a file found for another copy without a question when nobody is asked' {
        $first = New-FieldTemplate -Name 'Original' -Field 'Place'
        Invoke-Tool -Arguments @{ TemplateUrl = $first } -Answer '', '2', 'Town hall', 'Finance' | Should -Be 0
        $copy = New-FieldTemplate -Name 'Copy' -Field 'Place'

        Invoke-Tool -Arguments @{ TemplateUrl = $copy; NoPrompt = $true } | Should -Be 0

        $files = @(Get-ChildItem -LiteralPath $script:Out -Filter 'Copy*filled*.docx' | Sort-Object LastWriteTime)
        (Get-SpoTemplateField -Path $files[-1].FullName).Text | Should -Be 'Town hall'
    }

    It 'lists files kept that have some of the fields, asks which, and asks for what the file does not know' {
        $first = New-FieldTemplate -Name 'Original' -Field 'Place', 'Present'
        Invoke-Tool -Arguments @{ TemplateUrl = $first } -Answer '', '2', 'Town hall', '3', '', 'Pat; Alex', 'Finance' | Should -Be 0
        $copy = New-FieldTemplate -Name 'Copy' -Field 'Place', 'Present', 'Date'
        $global:ToolWordSaid.Clear()

        # The file kept is the first; the new field is asked for (fixed text), then
        # the names that are asked at every run.
        Invoke-Tool -Arguments @{ TemplateUrl = $copy } -Answer '', '2', '2026-11-26', 'Pat', 'Finance' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*Files kept before have fields*Use one of them?*Original*2 of 3 fields*None of them*'
        $files = @(Get-ChildItem -LiteralPath $script:Out -Filter 'Copy*filled*.docx' | Sort-Object LastWriteTime)
        @(Get-SpoTemplateField -Path $files[-1].FullName | ForEach-Object { $_.Text -replace "`n", '/' }) | Should -Be @('Town hall', '- Pat', '2026-11-26')
    }

    It 'goes on with the questions for the fields when none of the files kept is wanted' {
        $first = New-FieldTemplate -Name 'Original' -Field 'Place', 'Present'
        Invoke-Tool -Arguments @{ TemplateUrl = $first } -Answer '', '2', 'Town hall', '3', '', 'Pat; Alex', 'Finance' | Should -Be 0
        $copy = New-FieldTemplate -Name 'Copy' -Field 'Place', 'Present', 'Date'
        $global:ToolWordSaid.Clear()

        # None of them (the second line of the list), then not now.
        Invoke-Tool -Arguments @{ TemplateUrl = $copy } -Answer '2', '3', '', 'Finance' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*None of them*How shall the fields be filled in*'
        @(Get-ChildItem -LiteralPath (Join-Path $env:O365_SETTINGS_FOLDER 'fields') -Filter '*.json').Count | Should -Be 1
    }

    It 'makes the file for a person to fill in with every key in it, and takes a text where the source goes' {
        $fields = New-FieldTemplate -Name 'ByHand' -Field 'Place'
        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '2', '', '', 'Finance' | Should -Be 0
        $file = (Get-ChildItem -LiteralPath (Join-Path $env:O365_SETTINGS_FOLDER 'fields') -Filter '*.json').FullName

        $made = Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
        @($made.fields.Place.PSObject.Properties.Name) | Should -Be @('source', 'text', 'column', 'after', 'format')
        Get-ToolSaid | Should -BeLike '*The file is*user guide*'

        # What a person writes where the source goes.
        $made.fields.Place.source = 'Town hall'
        $made | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $file -Encoding utf8
        $global:ToolWordSaid.Clear()
        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer 'Finance' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*taken as a fixed text*Place*'
        (Get-Content -LiteralPath $file -Raw | ConvertFrom-Json).fields.Place.text | Should -Be 'Town hall'
        (Get-Content -LiteralPath $file -Raw | ConvertFrom-Json).fields.Place.source | Should -Be 'text'
        $files = @(Get-ChildItem -LiteralPath $script:Out -Filter 'ByHand*filled*.docx' | Sort-Object LastWriteTime)
        (Get-SpoTemplateField -Path $files[-1].FullName).Text | Should -Be 'Town hall'
    }

    It 'says that a column holds several values, and takes the first' {
        $fields = New-FieldTemplate -Name 'Several' -Field 'Number'

        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '', '1', '1', '', 'Finance' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*Number holds several values; 3.1 is taken, not: 2*'
    }

    It 'asks for a date again that is none' {
        $fields = New-FieldTemplate -Name 'Date' -Field 'Date'

        Invoke-Tool -Arguments @{ TemplateUrl = $fields } -Answer '', '3', 'dd.MM.yyyy', 'tomorrow', '2026-11-26', 'Finance' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*"tomorrow" is not a date*'
        $files = @(Get-ChildItem -LiteralPath $script:Out -Filter 'Date*filled*.docx' | Sort-Object LastWriteTime)
        (Get-SpoTemplateField -Path $files[-1].FullName).Text | Should -Be '26.11.2026'
    }

    It 'lists a value that is not in the document, so not in the PDF, with the row, the value and the item' {
        # Day is shown where there are notes, and where the notes are asked for; the
        # row of the party has none, so its day is nowhere.
        $body = @(
            Get-TestParagraph '{{#each row}}' 'Note'
            Get-TestParagraph '{{Subject}}' 'Head1'
            Get-TestParagraph '{{#if Notes}}' 'Note'
            Get-TestParagraph '{{Day}}' 'Note'
            Get-TestParagraph '{{/if}}' 'Note'
            Get-TestParagraph '{{/each}}' 'Note'
            Get-TestParagraph '{{#each row; only where Notes}}' 'Note'
            Get-TestParagraph '{{Day}}' 'Note'
            Get-TestParagraph '{{/each}}' 'Note'
            Get-TestParagraph '{{#without Nr, Notes}}' 'Note'
        )
        $lost = New-TestWordFile -Path (Join-Path $script:Folder 'lost.dotx') -Body $body
        Mock -ModuleName Office365Tools Get-PnPProperty { '/sites/team/Lists/Duties/DispForm.aspx' }
        Mock -ModuleName Office365Tools Read-SpoListRow {
            [pscustomobject]@{ ID = 5; Nr = '2'; Title = 'Party'; Notes = ''; Day = '19 November' }
            [pscustomobject]@{ ID = 6; Nr = '3'; Title = 'Invoice'; Notes = 'paid'; Day = '20 November' }
        }
        InModuleScope Office365Tools { $script:O365State.SiteUrl = 'https://contoso.sharepoint.com/sites/team' }
        try {
            Invoke-Tool -Arguments @{ TemplateUrl = $lost } -Answer '' | Should -Be 1
        }
        finally { InModuleScope Office365Tools { $script:O365State.SiteUrl = $null } }

        Get-ToolSaid | Should -BeLike '*Not in the document, so not in the PDF*Row 1 (Party): ''Day'' = ''19 November'' is not in the document, so not in the PDF.*List item: https://contoso.sharepoint.com/sites/team/Lists/Duties/DispForm.aspx?ID=5*Do not rely on this file*'
    }

    It 'goes on without them when told to' {
        $unfilled = New-ToolTemplate -Name 'fields' -Before $script:Empty

        Invoke-Tool -Arguments @{ TemplateUrl = $unfilled } -Answer '3', '', 'y', '' | Should -Be 0

        $global:ToolWordOpened.Count | Should -Be 1
    }

    It 'says what is wrong with a template and which columns there are, and asks again' {
        $wrong = New-ToolTemplate -Name 'wrong' -Value '{{Titel}}'

        Invoke-Tool -Arguments @{ TemplateUrl = $wrong } -Answer $script:Template, '', '' | Should -Be 0

        Get-ToolSaid | Should -BeLike '*no column for: Titel*{{Item no.}}  {{Subject}}  {{Notes}}  {{Day}}*{{#each row}}*Which Word template?*'
    }

    It 'opens the document again when it can no longer be filled' {
        $global:ToolWordInWord.Enqueue((New-ToolTemplate -Name 'broken' -Value '{{Notes}'))
        $global:ToolWordInWord.Enqueue($script:Template)

        Invoke-Tool -Answer '', '', '' | Should -Be 0

        $global:ToolWordOpened.Count | Should -Be 2
        Get-ToolSaid | Should -BeLike '*not written completely*'
    }

    It 'asks for the template''s address until one can be had, and stops on Enter' {
        Invoke-Tool -Arguments @{ TemplateUrl = '' } -Answer 'nonsense', '' | Should -Be 1

        Get-ToolSaid | Should -BeLike '*not the address of a Word template*No template, so nothing was made*'
    }

    It 'makes nothing of a view without rows' {
        Mock -ModuleName Office365Tools Read-SpoListRow {}

        Invoke-Tool | Should -Be 1

        $global:ToolWordOpened | Should -BeNullOrEmpty
        Test-Path -LiteralPath $script:Out | Should -BeTrue
        @(Get-ChildItem -LiteralPath $script:Out) | Should -BeNullOrEmpty
    }

    It 'runs without a question with a template named, and leaves only the results' {
        Invoke-Tool -Arguments @{ NoPrompt = $true } | Should -Be 0

        Should -Invoke Read-Host -Times 0 -Exactly
        $global:ToolWordOpened | Should -BeNullOrEmpty
        @(Get-ChildItem -LiteralPath $script:Out | ForEach-Object { $_.Name } | Sort-Object) |
            Should -Be @("Minutes $($script:Today) (filled).docx", "Minutes $($script:Today).pdf")
    }

    It 'stops where it may not ask and no template is named' {
        Invoke-Tool -Arguments @{ NoPrompt = $true; TemplateUrl = '' } | Should -Be 2

        Should -Invoke -ModuleName Office365Tools Convert-SpoWordToPdf -Times 0 -Exactly
    }

    It 'says which values the PDF does not hold' {
        Mock -ModuleName Office365Tools Test-SpoPdfContent {
            [pscustomobject]@{ Severity = 'Error'; RuleId = 'Pdf.MissingValue'; Message = 'Row 1 is missing'; Detail = [pscustomobject]@{ Value = 'paid' } }
        }

        Invoke-Tool -Answer '', '' | Should -Be 1

        Get-ToolSaid | Should -BeLike '*Row 1 is missing  `[paid`]*'
    }

    It 'keeps both documents in the report folder when the PDF is uploaded' {
        Mock Add-SpoDocument { [pscustomobject]@{ Url = "$FolderUrl/x.pdf"; FolderUrl = $FolderUrl } }

        Invoke-Tool -Arguments @{ OutputFolder = 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/Out' } -Answer '', '' | Should -Be 0

        Should -Invoke Add-SpoDocument -Times 1 -Exactly -ParameterFilter { $Path -like '*.pdf' }
        @(Get-ChildItem -LiteralPath $env:O365_REPORT_FOLDER | ForEach-Object { $_.Name } | Sort-Object) |
            Should -Be @("Minutes $($script:Today) (filled).docx", "Minutes $($script:Today).docx")
    }
}
