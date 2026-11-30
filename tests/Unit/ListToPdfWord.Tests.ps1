<#
    The Word output of "SharePoint list to PDF": the questions that say what goes
    into which place of a template, the file they are kept in, and the questions
    of a run.

    The script runs as a person runs it, with its answers typed in. SharePoint
    and Word are stood in for; the template is built by WordTemplate.Stubs.ps1
    and everything between is the real thing.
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
    $script:Template = New-TestWordTemplate -Path (Join-Path $script:Folder 'Letter.dotx')

    # The person's own folder, never the real one.
    $script:SavedSettings = $env:O365_SETTINGS_FOLDER
    $env:O365_SETTINGS_FOLDER = Join-Path $script:Folder 'own'
    $script:Mapping = Join-Path $env:O365_SETTINGS_FOLDER 'mappings/Letter - Duties.xml'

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
            OutputFolder = Join-Path $script:Folder 'out'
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

    # The first questions of a new template: where the list goes. Here into the
    # section 'Overview' (the first), under the heading Word numbers 2, with the
    # levels from 'Item no.' (the first column); Enter puts the title on the
    # headings and the other columns below each item. Then the field 'Readers' is
    # left alone.
    $script:SetUp = @(
        '1', '2', '2', '', '', ''
        '1', '1'
        ''
    )
    # The list at the end of the document, with every column, and then the
    # overview: what comes first in the tests that are about something else.
    $script:AtEnd = '5', '', '', '', ''
}

AfterAll {
    $env:O365_SETTINGS_FOLDER = $script:SavedSettings
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name ToolWordAnswers, ToolWordSaid, ToolWordView, ToolWordExport -Scope Global -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

Describe 'The tool, filling a Word template' {

    BeforeEach {
        Remove-Item -LiteralPath $env:O365_SETTINGS_FOLDER, (Join-Path $script:Folder 'out') -Recurse -Force -ErrorAction SilentlyContinue

        $global:ToolWordAnswers = [System.Collections.Generic.Queue[string]]::new()
        $global:ToolWordSaid = [System.Collections.Generic.List[string]]::new()
        $global:ToolWordExport = $null

        Mock Write-Host { $global:ToolWordSaid.Add([string]$Object) }
        Mock Read-Host { if ($global:ToolWordAnswers.Count -gt 0) { $global:ToolWordAnswers.Dequeue() } else { '' } }
        Mock Start-Process { }
        Mock Connect-O365 { }
        Mock Get-SpoListView { $global:ToolWordView }
        Mock -ModuleName Office365Tools Resolve-SpoListSelection {
            [pscustomobject]@{
                List = [pscustomobject]@{ Title = 'Duties' }; ViewTitle = 'Current'; ViewQuery = ''
                Column = @('Nr', 'Title', 'Notes', 'Day'); Header = @{ Nr = 'Item no.'; Title = 'Subject' }; RichText = @()
            }
        }
        Mock -ModuleName Office365Tools Read-SpoListRow {
            [pscustomobject]@{ Nr = '3.1'; Title = 'Invoice'; Notes = 'paid'; Day = '2026-11-19' }
            [pscustomobject]@{ Nr = '2'; Title = 'Party'; Notes = 'open'; Day = '2026-11-19' }
        }
        Mock -ModuleName Office365Tools Write-O365Log {}
        Mock -ModuleName Office365Tools Convert-SpoWordToPdf {
            Copy-Item -LiteralPath $DocumentPath -Destination (Join-Path (Split-Path -Parent $PdfPath) 'kept.docx') -Force
            Set-Content -LiteralPath $PdfPath -Value 'pdf'
        }
        Mock -ModuleName Office365Tools Test-SpoPdfContent {}
        Mock -ModuleName Office365Tools ConvertFrom-SpoPdfText { [pscustomobject]@{ PageCount = 1 } }
    }

    It 'asks what goes where, keeps it in the person''s folder, asks for the rest and makes the PDF' {
        # The set-up; then the fields asked for -- Place, Room, Inner -- and the
        # title of item 3, which has only a sub-item.
        Invoke-Tool -Answer ($script:SetUp + @('Bern', '', '', 'Finance')) | Should -Be 0

        $global:ToolWordAnswers.Count | Should -Be 0
        $said = $global:ToolWordSaid -join "`n"
        # The list is asked about before anything else.
        $said | Should -BeLike '*say where the list goes*Where does the column "Subject" go?*The places of the template*'
        $said | Should -BeLike '*1) Bookmark "Overview": from "1. Opening" to "3. Closing"*numbered as Word shows them*2.  ITEM*2.1  SUBITEM*'
        $said | Should -BeLike '*1) Field "Readers": ask each time*2) Field "Day": column "Day"*6) Bookmark "Overview" (4 paragraphs): heading 2. for each row*'
        $said | Should -BeLike '*"Item no.": numbers the headings*"Subject": bookmark "Overview": heading 2., heading 2.1*"Notes": below each item*'

        $kept = Read-SpoTemplateMapping -Path $script:Mapping
        $kept.Section[0].Block[0].LevelBy | Should -Be 'Nr'
        $kept.Section[0].Block[0].Line.Part.Column | Should -Be @('Title', 'Title')
        ($kept.Field | Where-Object Name -EQ 'Readers').Source | Should -Be 'Keep'

        $lines = @(Get-TestWordParagraph -Path (Join-Path $script:Folder 'out/kept.docx'))
        $lines | Should -Contain '|In Bern'
        # What has no line of its own is below its item.
        $lines | Should -Contain '|Notes: paid'
        $lines | Should -Contain '|Notes: open'
        @($lines | Where-Object { $_ -like 'List*' }) | Should -Be @('List1|Opening', 'List1|Party', 'List1|Finance', 'List2|Invoice', 'List1|Closing')
        @(Get-ChildItem -LiteralPath (Join-Path $script:Folder 'out') -Filter 'Letter *.pdf').Count | Should -Be 1
    }

    It 'offers the saved choices, and takes them as they are on Enter' {
        Invoke-Tool -Answer $script:SetUp | Should -Be 0
        $global:ToolWordSaid.Clear()

        Invoke-Tool -Answer '', 'Basel' | Should -Be 0

        $said = $global:ToolWordSaid -join "`n"
        $said | Should -BeLike '*Your saved choices*'
        $said | Should -Not -BeLike '*The places of the template*'
        Get-TestWordParagraph -Path (Join-Path $script:Folder 'out/kept.docx') | Should -Contain '|In Basel'
    }

    It 'puts every value of the list into the document, even when every question is answered with Enter' {
        Invoke-Tool | Should -Be 0

        $text = @(Get-TestWordParagraph -Path (Join-Path $script:Folder 'out/kept.docx')) -join "`n"
        foreach ($value in 'Party', 'open', 'Invoice', 'paid', '3.1', '2026-11-19') {
            $text.Contains($value) | Should -BeTrue -Because "'$value' is in the list"
        }
        (Read-SpoTemplateMapping -Path $script:Mapping).ListAtEnd | Should -BeTrue
    }

    It 'asks where the list goes when the saved choices give it no place' {
        $null = Export-SpoTemplateMapping -Mapping @{ Field = @(@{ Name = 'Place'; Source = 'Ask' }) } -Path $script:Mapping

        Invoke-Tool -Answer $script:SetUp | Should -Be 0

        ($global:ToolWordSaid -join "`n") | Should -BeLike '*Your saved choices*say where the list goes*'
        (Read-SpoTemplateMapping -Path $script:Mapping).Section[0].Name | Should -Be 'Overview'
    }

    It 'says what no longer fits, and asks for it again' {
        Invoke-Tool -Answer $script:SetUp | Should -Be 0
        $mapping = Read-SpoTemplateMapping -Path $script:Mapping
        $mapping.Section[0].Block[0].Line[0].Part[0].Column = 'Gone'
        $null = Export-SpoTemplateMapping -Mapping $mapping -Path $script:Mapping
        $global:ToolWordSaid.Clear()

        Invoke-Tool -Answer $script:AtEnd | Should -Be 0

        $said = $global:ToolWordSaid -join "`n"
        $said | Should -BeLike "*no column 'Gone'*say where the list goes*6) Bookmark ""Overview"" (4 paragraphs): as the template has it*"
        @((Read-SpoTemplateMapping -Path $script:Mapping).Section) | Should -BeNullOrEmpty
    }

    It 'asks for the title of an item once, though two sections need it' {
        Invoke-Tool -Answer $script:SetUp | Should -Be 0
        $body = (Get-SpoTemplatePlace -Path $script:Template).Section | Where-Object Name -EQ 'Body'
        $mapping = Read-SpoTemplateMapping -Path $script:Mapping
        $mapping.Section = @($mapping.Section) + @{
            Name = 'Body'; Fingerprint = $body.Fingerprint
            Block = @(@{
                    First = 6; Last = 12; Source = 'Rows'; LevelBy = 'Nr'
                    Line = @(@{ Index = 6; Part = @(@{ Index = 1; Source = 'Column'; Column = 'Title' }) })
                })
        }
        $null = Export-SpoTemplateMapping -Mapping $mapping -Path $script:Mapping

        # The saved choices as they are, the three fields, and one title.
        Invoke-Tool -Answer '', '', '', '', 'Finance' | Should -Be 0

        $lines = @(Get-TestWordParagraph -Path (Join-Path $script:Folder 'out/kept.docx'))
        $lines | Should -Contain 'List1|Finance'
        $lines | Should -Contain 'Head1|Finance'
    }

    It 'asks for the entries of a typed block until the first part is left empty' {
        # Section 'Body' (place 7): line 5 repeats for typed entries, its parts 3
        # and 4 asked for.
        $setUp = '7', '2', '5', '3', '1', '1', '3', '3', '', ''

        Invoke-Tool -Answer ($script:AtEnd + $setUp + @('', '', '', '', '26/1', 'Chairs', '26/2', '', '')) | Should -Be 0

        $global:ToolWordAnswers.Count | Should -Be 0
        @(Get-TestWordParagraph -Path (Join-Path $script:Folder 'out/kept.docx') | Where-Object { $_ -like 'Reference|+*' }) |
            Should -Be @('Reference|+>done>26/1>Chairs', 'Reference|+>done>26/2>')
    }

    It 'asks about lines each time, when they are chosen for it' {
        $setUp = '7', '3', '2', '', ''

        Invoke-Tool -Answer ($script:AtEnd + $setUp + @('', '', '', '', 'Good evening')) | Should -Be 0

        Get-TestWordParagraph -Path (Join-Path $script:Folder 'out/kept.docx') | Should -Contain 'Note|Good evening'
    }

    It 'asks again for lines that are not one run of the section''s lines' {
        $setUp = '7', '1', '2,4', '40', 'x', '', '', ''

        Invoke-Tool -Answer ($script:AtEnd + $setUp) | Should -Be 0

        @($global:ToolWordSaid | Where-Object { $_ -like '*paragraph numbers from 1 to 14*' }).Count | Should -Be 3
    }

    It 'stops where it may not ask and nothing says what goes where' {
        Invoke-Tool -Arguments @{ NoPrompt = $true } | Should -Be 2

        Should -Invoke -ModuleName Office365Tools Convert-SpoWordToPdf -Times 0 -Exactly
        Should -Invoke Read-Host -Times 0 -Exactly
    }

    It 'runs without a question with a template and a mapping named' {
        Invoke-Tool -Answer $script:SetUp | Should -Be 0
        $copy = Join-Path $script:Folder 'shared.xml'
        Copy-Item -LiteralPath $script:Mapping -Destination $copy
        Remove-Item -LiteralPath $env:O365_SETTINGS_FOLDER -Recurse -Force
        $global:ToolWordAnswers.Clear()

        Invoke-Tool -Arguments @{ NoPrompt = $true; MappingPath = $copy } | Should -Be 0

        Test-Path -LiteralPath $script:Mapping | Should -BeFalse
    }

    It 'proposes the lines of a section that show one item, from the headings that repeat' {
        . (Join-Path $script:RepoRoot 'packaging/ListToPdf/Export-Template.ps1')
        $line = { param($Index, $Level, $Text) [pscustomobject]@{ Index = $Index; Level = $Level; ListLevel = $null; Text = $Text } }
        $section = [pscustomobject]@{ Line = @(
                & $line 1 1 'Welcome'
                & $line 2 $null '...'
                & $line 3 1 'ITEM'
                & $line 4 $null '...'
                & $line 5 2 'ITEM'
                & $line 6 $null '...'
                & $line 7 2 'ITEM'
                & $line 8 $null '...'
                & $line 9 1 'Other business'
            )
        }

        Get-PatternRange -Section $section | Should -Be '3-8'
        Get-PatternRange -Section ([pscustomobject]@{ Line = @(& $line 1 1 'Welcome') }) | Should -Be '1'
        Get-PatternRange -Section ([pscustomobject]@{ Line = @((& $line 1 1 'Welcome'), (& $line 2 1 'Goodbye')) }) | Should -BeNullOrEmpty
    }

    It 'takes headings by the numbers Word shows, with everything under them' {
        . (Join-Path $script:RepoRoot 'packaging/ListToPdf/Export-Template.ps1')
        $line = { param($Index, $Level, $Label) [pscustomobject]@{ Index = $Index; Level = $Level; ListLevel = $null; Label = $Label; Text = 'x' } }
        $lines = (& $line 1 1 '5.'), (& $line 2 $null ''), (& $line 3 1 '6.'), (& $line 4 $null '>'), (& $line 5 1 '7.'),
        (& $line 6 2 '7.1'), (& $line 7 $null ''), (& $line 8 1 '8.')
        $headings = @(Get-SectionHeading -Line $lines)

        $headings.Key | Should -Be @('5', '6', '7', '7.1', '8')
        foreach ($typed in @{ Text = '6-7'; Lines = '3-7' }, @{ Text = '6.'; Lines = '3-4' }, @{ Text = '7'; Lines = '5-7' },
            @{ Text = '7.1'; Lines = '6-7' }, @{ Text = ' 6. - 7. '; Lines = '3-7' }, @{ Text = '8'; Lines = '8-8' }) {
            $range = ConvertFrom-HeadingRange -Text $typed.Text -Heading $headings -Count 8
            "$($range.First)-$($range.Last)" | Should -Be $typed.Lines -Because "'$($typed.Text)' was typed"
        }
        foreach ($wrong in '9', '7-6', '6-9', 'ITEM', '3-') {
            ConvertFrom-HeadingRange -Text $wrong -Heading $headings -Count 8 | Should -BeNullOrEmpty -Because "'$wrong' names no headings"
        }
    }

    It 'counts the headings itself where Word''s numbers do not tell them apart' {
        . (Join-Path $script:RepoRoot 'packaging/ListToPdf/Export-Template.ps1')
        $line = { param($Index) [pscustomobject]@{ Index = $Index; Level = 1; ListLevel = $null; Label = ''; Text = 'x' } }

        @(Get-SectionHeading -Line (& $line 1), (& $line 4)).Key | Should -Be @('1', '2')
    }

    It 'says which numbers each question takes' {
        Invoke-Tool -Answer '9' | Should -Be 0

        Should -Invoke Read-Host -ParameterFilter { $Prompt -like '*Number (1-5, Enter = *)*' }
        ($global:ToolWordSaid -join "`n") | Should -BeLike '*type a number between 1 and 5*'
    }

    It 'asks for the template''s address until one can be had, and stops on Enter' {
        Invoke-Tool -Arguments @{ TemplateUrl = '' } -Answer 'nonsense', '' | Should -Be 1

        ($global:ToolWordSaid -join "`n") | Should -BeLike '*not the address of a Word template*No template, so nothing was made*'
    }
}
