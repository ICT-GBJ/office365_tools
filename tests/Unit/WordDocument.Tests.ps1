<#
    Writing the rows of a list into a Word document where its placeholders say,
    and handing the result to Word.

    No tenant and no Word are needed: the list commands are mocked, the template
    is built by WordTemplate.Stubs.ps1, and Word is stood in for by objects that
    only record what was asked of them. One test runs the real Word, only when
    O365_TEST_WORD is set to 1.
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSUseDeclaredVarsMoreThanAssignments', '',
    Justification = 'The variables are consumed by -Skip on the tests below, which the analyzer does not trace.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSAvoidGlobalVars', '',
    Justification = 'A mock body runs in Pester''s own scope; what it shares with the test is global and removed afterwards.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSReviewUnusedParameter', '',
    Justification = 'The stand-ins declare the parameters the mocks are asked about.')]
param()

BeforeDiscovery {
    $withWord = $env:O365_TEST_WORD -eq '1'
}

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../../src/Office365Tools/Office365Tools.psd1') -Force
    Set-O365Language -Language en -SessionOnly
    . (Join-Path $PSScriptRoot 'WordTemplate.Stubs.ps1')

    $script:Folder = Join-Path ([System.IO.Path]::GetTempPath()) "o365-document-test-$([guid]::NewGuid().ToString('N'))"
    New-Item -Path $script:Folder -ItemType Directory -Force | Out-Null
    $script:Template = New-TestWordTemplate -Path (Join-Path $script:Folder 'Letter.dotx')

    # The PnP command that says where a list shows one of its items, to be mocked.
    Set-Item -Path 'function:global:Get-PnPProperty' -Value { param($ClientObject, $Property, $ErrorAction) }

    $script:Columns = 'Nr', 'Title', 'Notes', 'Decision', 'Owner', 'Meeting', 'Extra', 'Day'
    $script:Header = @{ Nr = 'Item no.'; Title = 'Subject' }
    $day = [datetime]::new(2026, 11, 19, 0, 0, 0, [System.DateTimeKind]::Unspecified)
    $person = { param($Name) [pscustomobject]@{ LookupValue = $Name; Email = 'someone@example.org' } }
    $row = {
        param($Nr, $Title, $Notes, $Decision, $Owner)
        [pscustomobject]@{ Nr = $Nr; Title = $Title; Notes = $Notes; Decision = $Decision; Owner = $Owner; Meeting = 'M-7'; Extra = $null; Day = $day }
    }
    # Out of order, with an item that has only a sub-item.
    $script:Rows = @(
        & $row '10' 'Last' 'after two' '' $null
        & $row '3.1' 'Invoice' '<p>All <strong>good</strong></p><p>Second</p>' 'Paid' (& $person 'Alex Example')
        & $row '2' 'Party' '<p>open</p>' 'Yes' @((& $person 'Pat Example'), (& $person 'Alex Example'))
    )

    # A template holding the lines given, each "style|text" or XML.
    function New-TestTemplate {
        [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
            'PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Writes a test file into a temporary folder.')]
        param([string[]]$Line, [string]$Header = '')

        $body = foreach ($one in $Line) {
            if ($one.StartsWith('<')) { $one }
            else {
                $style, $text = $one -split '\|', 2
                if ($null -eq $text) { Get-TestParagraph $style } else { Get-TestParagraph $text $style }
            }
        }
        New-TestWordFile -Path (Join-Path $script:Folder "$([guid]::NewGuid().ToString('N')).dotx") -Body $body -Header $Header
    }

    # Writes the rows into a template, the way an export does.
    function Write-TestList {
        param(
            [string]$Template = $script:Template,
            [object[]]$Row = $script:Rows,
            [hashtable]$ParentTitle = @{ '3' = 'Finance' }
        )

        InModuleScope Office365Tools -Parameters @{
            Template = $Template; Row = $Row; ParentTitle = $ParentTitle; Column = $script:Columns; Header = $script:Header
            Path = (Join-Path $script:Folder "$([guid]::NewGuid().ToString('N')).docx")
        } {
            param($Template, $Row, $ParentTitle, $Column, $Header, $Path)
            $document = Read-SpoWordDocument -Path $Template
            $plan = Get-SpoWordPlan -Document $document
            $plan.Problem | Should -BeNullOrEmpty
            $lookup = @(Get-SpoWordColumn -Selection ([pscustomobject]@{ Column = $Column; Header = $Header }))
            $resolved = Resolve-SpoWordPlan -Plan $plan -Column $lookup
            $resolved.Problem | Should -BeNullOrEmpty
            Write-SpoWordList -Document $document -Plan $plan -Resolved $resolved -Row $Row -Column $Column -Header $Header `
                -RichText 'Notes' -DateFormat 'dd.MM.yyyy' -ParentTitle $ParentTitle -Path $Path
        }
    }

    function Get-TestList {
        Mock -ModuleName Office365Tools Resolve-SpoListSelection {
            [pscustomobject]@{
                List = [pscustomobject]@{ Title = 'Duties' }; ViewTitle = $View; ViewQuery = ''
                Column = @('Nr', 'Title', 'Notes', 'Decision', 'Owner', 'Meeting', 'Extra', 'Day')
                Header = @{ Nr = 'Item no.'; Title = 'Subject'; Hidden = 'Not shown'; LinkTitle = 'Subject' }; RichText = @('Notes')
            }
        }
        Mock -ModuleName Office365Tools Read-SpoListRow { $global:WordRows }
        Mock -ModuleName Office365Tools Write-O365Log {}
    }
}

AfterAll {
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -Path 'function:global:Get-PnPProperty' -ErrorAction SilentlyContinue
    Remove-Variable -Name WordRows -Scope Global -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

Describe 'The text of a cell, in a document' {

    It 'keeps paragraphs, bullets, numbers and bold, italic and underlined words' {
        InModuleScope Office365Tools {
            $html = '<div><p>One <strong>bold</strong> and <span style="font-style: italic">slanted</span> line</p><ul><li>one</li><li><u>two</u></li></ul><ol><li>first</li><li>second</li></ol></div>'

            $paragraphs = @(ConvertTo-SpoWordText -Value $html -Html)
            $lines = @($paragraphs | ForEach-Object { @($_.Piece.Text) -join '' })

            $lines | Should -Be @('One bold and slanted line', "$([char]0x2022) one", "$([char]0x2022) two", '1. first', '2. second')
            ($paragraphs[0].Piece | Where-Object Bold).Text | Should -Be 'bold'
            ($paragraphs[0].Piece | Where-Object Italic).Text | Should -Be 'slanted'
            ($paragraphs[2].Piece | Where-Object Underline).Text | Should -Be 'two'
        }
    }

    It 'keeps the address of a link that can be followed, in rich text and in a Hyperlink column' {
        InModuleScope Office365Tools {
            $html = '<p>See <a href="https://example.org/a?x=1&amp;y=2">the <b>plan</b></a>, <a href="/sites/team/f.pdf">file</a>, <a href="javascript:run()">bad</a> and <a href="mailto:a@example.org">mail</a></p>'

            $paragraphs = @(ConvertTo-SpoWordText -Value $html -Html -SiteUrl 'https://contoso.sharepoint.com/sites/team')

            @($paragraphs[0].Piece | Where-Object Link | ForEach-Object { "$($_.Text)=$($_.Link)" }) | Should -Be @(
                'the =https://example.org/a?x=1&y=2', 'plan=https://example.org/a?x=1&y=2'
                'file=https://contoso.sharepoint.com/sites/team/f.pdf', 'mail=mailto:a@example.org')
            ($paragraphs[0].Piece | Where-Object { $_.Text -eq 'bad' }).Link | Should -BeNullOrEmpty
            ($paragraphs[0].Piece | Where-Object { $_.Text -eq 'plan' }).Bold | Should -BeTrue
            @(ConvertTo-SpoWordText -Value $html -Html).Piece.Where({ $_.Text -eq 'file' }).Link | Should -BeNullOrEmpty

            $column = ConvertTo-SpoWordText -Value ([pscustomobject]@{ Url = 'https://example.org/x'; Description = 'The plan' })
            "$($column.Piece[0].Text)=$($column.Piece[0].Link)" | Should -Be 'The plan=https://example.org/x'
            (ConvertTo-SpoWordText -Value ([pscustomobject]@{ Url = 'https://example.org/x'; Description = '' })).Piece[0].Text | Should -Be 'https://example.org/x'
            (ConvertTo-SpoWordText -Value ([pscustomobject]@{ Url = 'file:///c:/secret'; Description = 'Plan' })).Piece[0].Link | Should -BeNullOrEmpty
        }
    }

    It 'drops scripts, styles, pictures and comments' {
        InModuleScope Office365Tools {
            $html = '<style>p{}</style><!-- x --><p>a<img src="https://example.org/track.png"></p><script>run()</script><p>b</p><script>open'

            @(ConvertTo-SpoWordText -Value $html -Html | ForEach-Object { @($_.Piece.Text) -join '' }) | Should -Be @('a', 'b')
        }
    }

    It 'keeps the description of a picture, which is part of what the cell says' {
        InModuleScope Office365Tools {
            $paragraphs = @(ConvertTo-SpoWordText -Value '<p>Plan: <img src="https://example.org/p.png" alt="floor &amp; plan"></p>' -Html)

            @($paragraphs[0].Piece.Text) -join '' | Should -Be 'Plan: floor & plan'
        }
    }

    It 'makes a paragraph of every line of plain text, and none of nothing' {
        InModuleScope Office365Tools {
            @(ConvertTo-SpoWordText -Value "one`n`ntwo" | ForEach-Object { $_.Piece.Text }) | Should -Be @('one', 'two')
            @(ConvertTo-SpoWordText -Value $null) | Should -BeNullOrEmpty
            @(ConvertTo-SpoWordText -Value '<p> </p>' -Html) | Should -BeNullOrEmpty
        }
    }
}

Describe 'The order of the rows' {

    It 'takes them by their number and stands in for an item that only has sub-items' {
        InModuleScope Office365Tools -Parameters @{ Rows = $script:Rows } {
            param($Rows)

            $planned = @(Get-SpoWordRowOrder -Row $Rows -LevelBy 'Nr' -Deepest 2)

            @($planned | ForEach-Object { "$($_.Number)/$($_.Level)/$($_.Position)" }) |
                Should -Be @('2/1/3', '3/1/0', '3.1/2/2', '10/1/1')
        }
    }

    It 'needs no stand-in where there is one level, and puts rows without a number last' {
        InModuleScope Office365Tools {
            $rows = [pscustomobject]@{ Nr = '' }, [pscustomobject]@{ Nr = 'No. 4.2' }, [pscustomobject]@{ Nr = '04.1' }

            $planned = @(Get-SpoWordRowOrder -Row $rows -LevelBy 'Nr' -Deepest 1)

            @($planned | ForEach-Object { "$($_.Number)/$($_.Level)" }) | Should -Be @('4.1/1', '4.2/1', '/1')
        }
    }

    It 'sorts by the columns named, and else leaves the order of the view' {
        InModuleScope Office365Tools -Parameters @{ Rows = $script:Rows } {
            param($Rows)

            @(Get-SpoWordRowOrder -Row $Rows -SortBy 'Title').Row.Title | Should -Be @('Invoice', 'Last', 'Party')
            @(Get-SpoWordRowOrder -Row $Rows).Row.Title | Should -Be @('Last', 'Invoice', 'Party')
        }
    }
}

Describe 'Writing a list into a document' {

    BeforeAll {
        $script:Written = Write-TestList
        $script:Lines = @(Get-TestWordParagraph -Path $script:Written.Path)
        $script:Header1 = @(Get-TestWordParagraph -Path $script:Written.Path -Name 'word/header1.xml')
    }

    It 'repeats the block for every row, under the heading its number asks for' {
        $from = $script:Lines.IndexOf('Head1|Opening')
        $to = $script:Lines.IndexOf('Head1|Closing')

        $script:Lines[($from + 1)..($to - 1)] | Should -Be @(
            'Head1|Party'
            'Note|open'
            'Marked|Yes'
            'Reference|2>Pat Example/Alex Example'
            'Note|Day: 19.11.2026'
            # Item 3 is not in the list: its heading, with the title given.
            'Head1|Finance'
            'Head2|Invoice'
            'Note|All good'
            'Note|Second'
            'Marked|Paid'
            'Reference|3.1>Alex Example'
            'Note|Day: 19.11.2026'
            # No decision and no owner: no empty line, and no tab left over.
            'Head1|Last'
            'Note|after two'
            'Reference|10'
            'Note|Day: 19.11.2026'
        )
    }

    It 'holds every value of the list' {
        $text = ($script:Lines + $script:Header1) -join "`n"

        foreach ($value in '10', 'Last', 'after two', '3.1', 'Invoice', 'All good', 'Second', 'Paid', 'Alex Example',
            '2', 'Party', 'open', 'Yes', 'Pat Example', 'M-7', '19.11.2026') {
            $text.Contains($value) | Should -BeTrue -Because "'$value' is in the list"
        }
        $script:Written.Missing | Should -BeNullOrEmpty
    }

    It 'looks for every value of the list in the PDF, with the row and the heading of its column' {
        $said = @($script:Written.Cell | ForEach-Object { "$($_.Row)|$($_.Column)|$($_.Text)" })

        foreach ($cell in '1|Item no.|10', '1|Subject|Last', '2|Notes|All good', '2|Notes|Second', '2|Owner|Alex Example',
            '3|Owner|Pat Example', '3|Decision|Yes', '3|Day|19.11.2026', '0|Subject|Finance') {
            $said | Should -Contain $cell
        }
    }

    It 'holds every value of the list, even when the document names one column only' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{/each}}'

        $written = Write-TestList -Template $template
        $text = @(Get-TestWordParagraph -Path $written.Path) -join "`n"

        foreach ($value in '3.1', 'Invoice', 'All good', 'Second', 'Paid', 'Alex Example', 'Pat Example', 'M-7', '19.11.2026') {
            $text.Contains($value) | Should -BeTrue -Because "'$value' is in the list"
        }
        $written.Missing | Should -BeNullOrEmpty
        $written.Appended | Sort-Object | Should -Be @('Day', 'Decision', 'Item no.', 'Meeting', 'Notes', 'Owner')
    }

    It 'writes each value outside a block once, and drops a line left empty there' {
        $script:Lines | Should -Contain 'Normal|Meeting M-7'
        @($script:Lines | Where-Object { $_ -like '*Extra*' -or $_ -like '*{{*' }) | Should -BeNullOrEmpty
        $script:Header1 | Should -Be @('Normal|Minutes of M-7')
    }

    It 'names each of several values outside a block' {
        $other = $script:Rows[0].PSObject.Copy()
        $other.Meeting = 'M-8'

        $written = Write-TestList -Row (@($other) + $script:Rows[1..2])

        Get-TestWordParagraph -Path $written.Path -Name 'word/header1.xml' | Should -Be @('Normal|Minutes of M-8, M-7')
    }

    It 'repeats the row of a table, and keeps a cell without a value' {
        $table = $script:Lines.IndexOf('Normal|Owner')

        $script:Lines[($table + 1)..($table + 9)] | Should -Be @(
            'Normal|10', 'Normal|Last', 'Normal|'
            'Normal|3.1', 'Normal|Invoice', 'Normal|Alex Example'
            'Normal|2', 'Normal|Party', 'Normal|Pat Example/Alex Example'
        )
    }

    It 'leaves what a person typed, and what the template says, as it is' {
        $script:Lines[0..2] | Should -Be @('|dd.mm.yyyy', '|In Town', '|Click to enter')
        $script:Lines[-1] | Should -Be 'Normal|The end'
        Get-TestWordPart -Path $script:Written.Path | Should -BeLike '*<w:b /><*>Town</w:t>*'
    }

    It 'is a document, not a template, and the template is as it was' {
        Get-TestWordPart -Path $script:Written.Path -Name '[Content_Types].xml' | Should -BeLike '*wordprocessingml.document.main+xml*'
        Get-TestWordPart -Path $script:Template | Should -BeLike '*{{#each row; level from Item no.}}*'
    }

    It 'keeps rich text in its paragraphs, and its bold words bold' {
        $xml = Get-TestWordPart -Path $script:Written.Path

        $xml | Should -Match '<w:r><w:rPr><w:b ?/></w:rPr><w:t xml:space="preserve">good</w:t></w:r>'
    }

    It 'writes rich text into a numbered line as one paragraph, so its mark stands once' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Marked|{{Notes}}', 'Note|{{/each}}'

        $written = Write-TestList -Template $template -Row $script:Rows[1]

        Get-TestWordParagraph -Path $written.Path | Should -Contain 'Marked|All good/Second'
    }

    It 'says which item Word numbers otherwise than the list' {
        # Opening, 2, 3 and 3.1 are as the list says; the next heading is 4, not 10.
        @($script:Written.Numbering | ForEach-Object { "$($_.List)>$($_.Document)" }) | Should -Be @('10>4')
    }

    It 'writes an ellipsis for an item that was given no title' {
        $written = Write-TestList -ParentTitle @{}

        Get-TestWordParagraph -Path $written.Path | Should -Contain "Head1|$([char]0x2026)"
    }

    It 'keeps a numbered heading without a title, which Word counts' {
        $untitled = $script:Rows[2].PSObject.Copy()
        $untitled.Title = ''

        $written = Write-TestList -Row $untitled

        $lines = @(Get-TestWordParagraph -Path $written.Path)
        $lines[$lines.IndexOf('Head1|Opening') + 1] | Should -Be 'Head1|'
        $written.Numbering | Should -BeNullOrEmpty
    }

    It 'leaves out a column the document says to leave out' {
        $template = New-TestTemplate -Line 'Note|{{#without Day, Meeting}}', 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{/each}}'

        $written = Write-TestList -Template $template -Row $script:Rows[0]

        $written.Appended | Should -Be @('Item no.', 'Notes')
        $written.Cell.Column | Should -Not -Contain 'Day'
        $written.Missing | Should -BeNullOrEmpty
        @(Get-TestWordParagraph -Path $written.Path) -join "`n" | Should -Not -BeLike '*19.11.2026*'
    }

    It 'writes below an item what the heading of its level does not show' {
        $template = New-TestTemplate -Line 'Note|{{#each row; level from Item no.}}',
        'Head1|{{Subject}}', 'Note|{{Notes}}', 'Head2|{{Subject}}', 'Marked|{{Decision}}', 'Note|{{/each}}'

        $written = Write-TestList -Template $template -Row $script:Rows[1..2]

        $lines = @(Get-TestWordParagraph -Path $written.Path)
        # Item 2 has no line for its decision on level 1, item 3.1 none for its
        # notes on level 2.
        $lines | Should -Contain 'Note|Decision: Yes'
        $lines | Should -Contain 'Note|Notes: All good'
        $lines | Should -Contain 'Marked|Paid'
        $lines | Should -Not -Contain 'Marked|Yes'
        $written.Missing | Should -BeNullOrEmpty
    }

    It 'takes the levels of a numbered list where a template has no headings' {
        $template = New-TestTemplate -Line 'Note|{{#each row; level from Item no.}}', 'List1|{{Subject}}', 'List2|{{Subject}}', 'Note|{{/each}}',
        'Note|{{#without Notes, Decision, Owner, Meeting, Day}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Be @('List1|Party', 'List1|Finance', 'List2|Invoice', 'List1|Last')
    }

    It 'repeats every line for every row without levels, in the order asked for' {
        $template = New-TestTemplate -Line 'Note|{{#each row; sorted by Subject}}', 'Head1|{{Subject}}', 'Note|then', 'Note|{{/each}}'

        $written = Write-TestList -Template $template

        @(Get-TestWordParagraph -Path $written.Path | Where-Object { $_ -like 'Head1|*' }) | Should -Be @('Head1|Invoice', 'Head1|Last', 'Head1|Party')
        @(Get-TestWordParagraph -Path $written.Path | Where-Object { $_ -eq 'Note|then' }).Count | Should -Be 3
    }

    It 'repeats one line that holds both markers' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}{{Subject}}: {{Decision}}{{/each}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Select-Object -First 1 | Should -Be 'Note|Last:'
        Get-TestWordParagraph -Path $written.Path | Should -Contain 'Note|Invoice: Paid'
    }

    It 'writes only the rows that have a value where the block says, and asks nothing of the others' {
        $template = New-TestTemplate -Line 'Note|{{#each row; only where Decision}}', 'Note|{{Subject}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Decision, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Note|Invoice', 'Note|Party')
        $written.Missing | Should -BeNullOrEmpty
        $written.Cell.Text | Should -Not -Contain 'Last'
    }

    It 'checks the values of a row that one block leaves out and another writes' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Subject}}', 'Note|{{/each}}',
        'Note|{{#each row; only where Decision}}', 'Note|{{Decision}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Note|Last', 'Note|Invoice', 'Note|Party', 'Note|Paid', 'Note|Yes')
        $written.Missing | Should -BeNullOrEmpty
        $written.Cell.Text | Should -Contain 'Last'
    }

    It 'writes the lines of a condition for a row that has a value there, and the others for one that has none' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{#if Decision}}', 'Marked|{{Decision}}',
        'Note|{{#else}}', 'Reference|no decision', 'Note|{{/if}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Be @(
            'Head1|Last', 'Reference|no decision'
            'Head1|Invoice', 'Marked|Paid'
            'Head1|Party', 'Marked|Yes'
        )
        $written.Missing | Should -BeNullOrEmpty
    }

    It 'writes what a condition holds for rows that have a value in the column, and nothing else' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{#if Owner}}', 'Reference|{{Nr}}{tab}{{Owner}}',
        'Note|{{/if}}', 'Note|{{/each}}', 'Note|{{#without Notes, Decision, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Be @(
            # What its own heading has no line for stands below it.
            'Head1|Last', 'Reference|Item no.: 10'
            'Head1|Invoice', 'Reference|3.1>Alex Example'
            'Head1|Party', 'Reference|2>Pat Example/Alex Example'
        )
        $written.Appended | Should -Be @('Item no.')
    }

    It 'asks for the text of the value: <Is>' -ForEach @(
        @{
            Is = 'Decision is yes'; Else = 'decision: {{Decision}}'
            Expected = @('Head1|Last', 'Head1|Invoice', 'Reference|decision: Paid', 'Head1|Party', 'Marked|Yes')
        }
        @{
            Is = 'Decision is not Paid'; Else = 'paid: {{Decision}}'
            Expected = @('Head1|Last', 'Head1|Invoice', 'Reference|paid: Paid', 'Head1|Party', 'Marked|Yes')
        }
        @{
            Is = 'Decision ist nicht  "PAID"'; Else = 'bezahlt: {{Decision}}'
            Expected = @('Head1|Last', 'Head1|Invoice', 'Reference|bezahlt: Paid', 'Head1|Party', 'Marked|Yes')
        }
    ) {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', "Note|{{#if $Is}}", 'Marked|{{Decision}}',
        'Note|{{#else}}', "Reference|$Else", 'Note|{{/if}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Be $Expected
        $written.Missing | Should -BeNullOrEmpty
    }

    It 'takes a value that stands for nothing as no value, and an empty one as none' {
        $none = $script:Rows[1].PSObject.Copy()
        $none.Decision = 'n/a'
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{#if Decision is not n/a}}',
        'Marked|{{Decision}}', 'Note|{{#else}}', 'Reference|nothing decided: {{Decision}}', 'Note|{{/if}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template -Row @($script:Rows[0], $none, $script:Rows[2])

        # An empty value is not the dash either, so it is written (and is nothing).
        Get-TestWordParagraph -Path $written.Path | Should -Be @(
            'Head1|Last'
            'Head1|Invoice', 'Reference|nothing decided: n/a'
            'Head1|Party', 'Marked|Yes'
        )
        $written.Missing | Should -BeNullOrEmpty
    }

    It 'takes a text the document names as no value in every column' {
        $make = {
            param($Nr, $Title, $Notes, $Decision, $Owner)
            $row = $script:Rows[1].PSObject.Copy()
            $row.Nr = $Nr; $row.Title = $Title; $row.Notes = $Notes; $row.Decision = $Decision; $row.Owner = $Owner
            $row
        }
        $none = [pscustomobject]@{ LookupValue = 'N/A'; Email = 'x@example.org' }
        $rows = @(
            & $make '1' 'First' '<p>N/A</p>' 'n/a' $null
            & $make '2' 'Second' '<p>real</p>' 'Paid' $script:Rows[1].Owner
            & $make '3' 'Third' '' ' N/A ' $none
            & $make '4' 'Fourth' '' 'n/a yet' $null
        )
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Marked|{{Decision}}', 'Note|{{Notes}}',
        'Reference|{{Nr}}{tab}{{Owner}}', 'Note|{{/each}}', 'Note|{{#empty n/a}}', 'Note|{{#without Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template -Row $rows

        Get-TestWordParagraph -Path $written.Path | Should -Be @(
            'Head1|First', 'Reference|1'
            'Head1|Second', 'Marked|Paid', 'Note|real', 'Reference|2>Alex Example'
            'Head1|Third', 'Reference|3'
            'Head1|Fourth', 'Marked|n/a yet', 'Reference|4'
        )
        $written.Missing | Should -BeNullOrEmpty
        # What stands for no value is not looked for in the PDF.
        $written.Cell.Text | Should -Not -Contain 'n/a'
        $written.Cell.Text | Should -Not -Contain 'N/A'
        $written.Cell.Text | Should -Contain 'n/a yet'
    }

    It 'asks a condition and a filter whether there is a value, as the document says' {
        $make = {
            param($Title, $Decision)
            $row = $script:Rows[1].PSObject.Copy()
            $row.Title = $Title; $row.Decision = $Decision
            $row
        }
        $template = New-TestTemplate -Line 'Note|{{#each row; only where Decision}}', 'Head1|{{Subject}}', 'Note|{{#if Decision}}',
        'Marked|{{Decision}}', 'Note|{{#else}}', 'Reference|none', 'Note|{{/if}}', 'Note|{{/each}}',
        'Note|{{#empty n/a}}', 'Note|{{#without Nr, Notes, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template -Row @((& $make 'First' 'n/a'), (& $make 'Second' 'Paid'), (& $make 'Third' 'N/A'))

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Head1|Second', 'Marked|Paid')
        $written.Missing | Should -BeNullOrEmpty
    }

    It 'writes a text as it is where the document names none, and a later write does not remember one' {
        $row = $script:Rows[1].PSObject.Copy()
        $row.Decision = 'n/a'
        $marked = New-TestTemplate -Line 'Note|{{#each row}}', 'Marked|{{Decision}}', 'Note|{{/each}}', 'Note|{{#empty n/a}}',
        'Note|{{#without Nr, Title, Notes, Owner, Meeting, Extra, Day}}'
        $plain = New-TestTemplate -Line 'Note|{{#each row}}', 'Marked|{{Decision}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Title, Notes, Owner, Meeting, Extra, Day}}'

        # Nothing is left of the block, but a document ends with a paragraph.
        Get-TestWordParagraph -Path (Write-TestList -Template $marked -Row $row).Path | Should -Be @('Note|')
        Get-TestWordParagraph -Path (Write-TestList -Template $plain -Row $row).Path | Should -Be @('Marked|n/a')
    }

    It 'writes what surrounds a block only where the block has rows' -ForEach @(
        @{ Where = 'Decision'; Expected = @('Head1|Decisions', 'Note|Invoice', 'Note|Party', 'Note|end') }
        @{ Where = 'Extra'; Expected = @('Note|end') }
    ) {
        $template = New-TestTemplate -Line 'Note|{{#if rows}}', 'Head1|Decisions', "Note|{{#each row; only where $Where}}", 'Note|{{Subject}}',
        'Note|{{/each}}', 'Note|{{/if}}', 'Note|end', 'Note|{{#without Nr, Notes, Decision, Owner, Meeting, Extra, Day}}'
        $rows = if ($Where -eq 'Extra') { $script:Rows } else { $script:Rows[1..2] }

        $written = Write-TestList -Template $template -Row $rows

        Get-TestWordParagraph -Path $written.Path | Should -Be $Expected
    }

    It 'writes the other lines of a condition on rows where the block has none' {
        $template = New-TestTemplate -Line 'Note|{{#if rows}}', "Note|{{#each row; only where Extra}}", 'Note|{{Subject}}', 'Note|{{/each}}',
        'Note|{{#else}}', 'Note|nothing', 'Note|{{/if}}', 'Note|{{#without Nr, Notes, Decision, Owner, Meeting, Extra, Day}}'

        Get-TestWordParagraph -Path (Write-TestList -Template $template).Path | Should -Be @('Note|nothing')
    }

    It 'writes the heading of an item once, though several rows belong to it' {
        $second = $script:Rows[2].PSObject.Copy()
        $second.Title = 'Party'
        $second.Notes = '<p>closed</p>'
        $template = New-TestTemplate -Line 'Note|{{#each row; level from Item no.}}', 'Head1|{{Item no.}} {{Subject}}',
        'Head2|{{Item no.}} {{Subject}}', 'Note|{{Notes}}', 'Note|{{/each}}',
        'Note|{{#without Decision, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template -Row @($script:Rows[2], $second)

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Head1|2 Party', 'Note|open', 'Note|closed')
        $written.Missing | Should -BeNullOrEmpty
        $written.Appended | Should -BeNullOrEmpty
    }

    It 'writes below an item what a later row says otherwise in the heading' {
        $second = $script:Rows[2].PSObject.Copy()
        $second.Title = 'Party, second part'
        $template = New-TestTemplate -Line 'Note|{{#each row; level from Item no.}}', 'Head1|{{Item no.}} {{Subject}}',
        'Head2|{{Item no.}} {{Subject}}', 'Note|{{Decision}}', 'Note|{{/each}}',
        'Note|{{#without Notes, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template -Row @($script:Rows[2], $second)

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Head1|2 Party', 'Note|Yes', 'Note|Yes', 'Note|Subject: Party, second part')
        $written.Missing | Should -BeNullOrEmpty
        $written.Appended | Should -Be @('Subject')
    }

    It 'takes the lines that show the numbers for the headings where a template has no heading styles' {
        $template = New-TestTemplate -Line 'Note|{{#each row; level from Item no.}}', 'Note|{{Item no.}}. {{Subject}}',
        'Note|{{Item no.}} {{Subject}}', 'Marked|{{Decision}}', 'Note|{{/each}}',
        'Note|{{#without Notes, Owner, Meeting, Extra, Day}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Be @(
            'Note|2. Party', 'Marked|Yes'
            'Note|3. Finance'
            'Note|3.1 Invoice', 'Marked|Paid'
            'Note|10. Last'
        )
        $written.Missing | Should -BeNullOrEmpty
    }

    It 'keeps what follows the last of several placeholders in one line' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Subject}}: {{Decision}}, {{Meeting}}.', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Owner, Extra, Day}}'

        $written = Write-TestList -Template $template -Row $script:Rows[1]

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Note|Invoice: Paid, M-7.')
    }

    It 'says of a value that was written nowhere what it is, which row, and which item' {
        # Owner is shown where there is a decision, and where there is an extra; the
        # first row has neither, and its owner is nowhere.
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{#if Decision}}', 'Reference|{{Owner}}',
        'Note|{{/if}}', 'Note|{{/each}}', 'Note|{{#each row; only where Extra}}', 'Reference|{{Owner}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Decision, Meeting, Extra, Day}}'
        $row = $script:Rows[1].PSObject.Copy()
        $row.Decision = ''
        $row | Add-Member -NotePropertyName ID -NotePropertyValue 42

        $written = Write-TestList -Template $template -Row $row

        $written.Missing.Count | Should -Be 1
        $written.Missing[0].Row | Should -Be 1
        $written.Missing[0].Column | Should -Be 'Owner'
        $written.Missing[0].Value | Should -Be 'Alex Example'
        $written.Missing[0].Label | Should -Be 'Invoice'
        $written.Missing[0].Id | Should -Be 42
    }

    It 'keeps what is said of a long value short, and of a row that has no title says its first column' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{#if Decision}}', 'Reference|{{Notes}}', 'Note|{{/if}}', 'Note|{{/each}}',
        'Note|{{#each row; only where Extra}}', 'Reference|{{Notes}}', 'Note|{{/each}}', 'Note|{{#without Nr, Title, Decision, Owner, Meeting, Extra, Day}}'
        $row = $script:Rows[1].PSObject.Copy()
        $row.Decision = ''
        $row.Title = ''
        $row.Notes = 'word ' * 40

        $lost = (Write-TestList -Template $template -Row $row).Missing[0]

        $lost.Value.Length | Should -Be 80
        $lost.Value | Should -BeLike '*...'
        $lost.Label | Should -Be '3.1'
        $lost.Id | Should -BeNullOrEmpty
    }

    It 'writes a link from a Hyperlink column as a link the document holds, and says so' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Extra}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Title, Notes, Decision, Owner, Meeting, Day}}'
        $row = $script:Rows[0].PSObject.Copy()
        $row.Extra = [pscustomobject]@{ Url = 'https://example.org/plan'; Description = 'The plan' }

        $written = Write-TestList -Template $template -Row $row

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Note|The plan')
        $xml = Get-TestWordPart -Path $written.Path
        $xml | Should -Match '<w:hyperlink [^>]*r:id="rIdLink1"[^>]*><w:r><w:rPr><w:color w:val="0563C1" ?/><w:u w:val="single" ?/></w:rPr><w:t[^>]*>The plan</w:t></w:r></w:hyperlink>'
        Get-TestWordPart -Path $written.Path -Name 'word/_rels/document.xml.rels' |
            Should -Match 'Target="https://example.org/plan"'
        @($written.Link.Href) | Should -Be @('https://example.org/plan')
        $written.Missing | Should -BeNullOrEmpty
        $written.Cell.Text | Should -Contain 'The plan'
    }

    It 'writes a link between the text around it, whichever placeholder comes first' -ForEach @(
        @{ Line = 'See {{Extra}} now, {{Meeting}}.'; Expected = 'Note|See The plan now, M-7.' }
        @{ Line = '{{Meeting}} then {{Extra}}'; Expected = 'Note|M-7 then The plan' }
        @{ Line = '{{Extra}}'; Expected = 'Note|The plan' }
        @{ Line = '{{Extra}} and {{Extra}}'; Expected = 'Note|The plan and The plan' }
    ) {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', "Note|$Line", 'Note|{{/each}}',
        'Note|{{#without Nr, Title, Notes, Decision, Owner, Meeting, Day}}'
        $row = $script:Rows[0].PSObject.Copy()
        $row.Extra = [pscustomobject]@{ Url = 'https://example.org/plan'; Description = 'The plan' }

        $written = Write-TestList -Template $template -Row $row

        Get-TestWordParagraph -Path $written.Path | Should -Be @($Expected)
        $xml = Get-TestWordPart -Path $written.Path
        [regex]::Matches($xml, '<w:hyperlink ').Count | Should -Be ([regex]::Matches($Line, 'Extra').Count)
        # The same address is one relationship.
        [regex]::Matches((Get-TestWordPart -Path $written.Path -Name 'word/_rels/document.xml.rels'), 'rIdLink').Count | Should -Be 1
        $written.Missing | Should -BeNullOrEmpty
    }

    It 'keeps the links of rich text where they stand in it' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Notes}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Title, Decision, Owner, Meeting, Extra, Day}}'
        $row = $script:Rows[0].PSObject.Copy()
        $row.Notes = '<p>Read <a href="https://example.org/doc">the <i>doc</i></a> now</p><p>Then <a href="https://example.org/two">two</a></p>'

        $written = Write-TestList -Template $template -Row $row

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Note|Read the doc now', 'Note|Then two')
        $xml = Get-TestWordPart -Path $written.Path
        [regex]::Matches($xml, '<w:hyperlink ').Count | Should -Be 3
        @($written.Link.Href | Sort-Object) | Should -Be @('https://example.org/doc', 'https://example.org/two')
        $written.Cell.Text | Should -Contain 'Read the doc now'
    }

    It 'writes a link in a header as text, which has no place for one' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Subject}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Decision, Owner, Meeting, Day}}' -Header 'See {{Extra}}'
        $row = $script:Rows[0].PSObject.Copy()
        $row.Extra = [pscustomobject]@{ Url = 'https://example.org/plan'; Description = 'The plan' }

        $written = Write-TestList -Template $template -Row $row

        Get-TestWordParagraph -Path $written.Path -Name 'word/header1.xml' | Should -Be @('Normal|See The plan')
        Get-TestWordPart -Path $written.Path -Name 'word/header1.xml' | Should -Not -BeLike '*hyperlink*'
        $written.Link | Should -BeNullOrEmpty
    }

    It 'writes an address that cannot be followed as text, and touches nothing when there is no link' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Extra}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Title, Notes, Decision, Owner, Meeting, Day}}'
        $row = $script:Rows[0].PSObject.Copy()
        $row.Extra = [pscustomobject]@{ Url = 'file:///c:/secret'; Description = 'The plan' }

        $written = Write-TestList -Template $template -Row $row

        Get-TestWordParagraph -Path $written.Path | Should -Be @('Note|The plan')
        Get-TestWordPart -Path $written.Path | Should -Not -BeLike '*hyperlink*'
        Get-TestWordPart -Path $written.Path -Name 'word/_rels/document.xml.rels' | Should -Be (Get-TestWordPart -Path $script:Template -Name 'word/_rels/document.xml.rels')
        $written.Link | Should -BeNullOrEmpty
    }

    It 'writes a date in the format of its placeholder, and looks for that in the PDF' {
        $template = New-TestTemplate -Line 'Note|Held in {{Day:yyyy}}', 'Note|{{#each row}}', 'Note|{{Subject}}', 'Note|{{/each}}'

        $written = Write-TestList -Template $template

        Get-TestWordParagraph -Path $written.Path | Should -Contain 'Note|Held in 2026'
        @($written.Cell | Where-Object Column -EQ 'Day').Text | Sort-Object -Unique | Should -Be '2026'
    }

    It 'removes a table row whose placeholders are all empty' {
        $table = Get-TestTable -Row @(, @('{{#each row}}Decided', '{{Decision}}{{/each}}'))
        $template = New-TestTemplate -Line $table, 'Note|after'

        $written = Write-TestList -Template $template

        @(Get-TestWordParagraph -Path $written.Path | Where-Object { $_ -eq 'Normal|Decided' }).Count | Should -Be 2
    }

    It 'writes what a table block has no place for into the last cell of the row' {
        $table = Get-TestTable -Row @(, @('{{#each row}}x', '{{Subject}}{{/each}}'))
        $template = New-TestTemplate -Line $table, 'Note|{{#without Notes, Decision, Owner, Meeting, Day}}'

        $written = Write-TestList -Template $template -Row $script:Rows[0]

        $xml = [xml](Get-TestWordPart -Path $written.Path)
        $cells = $xml.GetElementsByTagName('w:tc')
        $cells[1].InnerText | Should -Be 'LastItem no.: 10'
    }

    It 'gives repeated pictures numbers of their own, and keeps the bookmarks' {
        $picture = '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="1" name="p"/></wp:inline></w:drawing></w:r></w:p>'
        $marked = '<w:p><w:bookmarkStart w:id="3" w:name="List"/><w:r><w:t>{{#each row}}</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>'
        $template = New-TestTemplate -Line $marked, $picture, 'Note|{{Subject}}', 'Note|{{/each}}'

        $written = Write-TestList -Template $template

        $xml = [xml](Get-TestWordPart -Path $written.Path)
        $numbers = @($xml.GetElementsByTagName('wp:docPr') | ForEach-Object { $_.id })
        $numbers.Count | Should -Be 3
        @($numbers | Sort-Object -Unique).Count | Should -Be 3
        @($xml.GetElementsByTagName('w:bookmarkStart')).Count | Should -Be 1
        @($xml.GetElementsByTagName('w:bookmarkEnd')).Count | Should -Be 1
    }
}

Describe 'Get-SpoTemplateDraft' {

    BeforeEach {
        Get-TestList
        $global:WordRows = $script:Rows
    }

    It 'says what the document shows, what goes below, who needs a title and what is empty' {
        $draft = Get-SpoTemplateDraft -Library Duties -Path $script:Template

        $draft.RowCount | Should -Be 3
        $draft.Block[0].LevelBy | Should -Be 'Item no.'
        $draft.Block[0].Level | Should -Be 2
        $draft.Block[0].Column | Should -Be @('Subject', 'Notes', 'Decision', 'Item no.', 'Owner')
        $draft.Outside | Should -Be @('Meeting', 'Extra')
        $draft.Below | Should -Be @('Day')
        $draft.LeftOut | Should -BeNullOrEmpty
        $draft.Parent | Should -Be @('3')
        $draft.Unfilled | Should -Be @('Room')
    }

    It 'says which rows a block takes, and does not ask for the title of an item only the others have' {
        $template = New-TestTemplate -Line 'Note|{{#each row; level from Item no.; only where Decision}}', 'Head1|{{Subject}}', 'Head2|{{Subject}}',
        'Note|{{/each}}'

        $draft = Get-SpoTemplateDraft -Library Duties -Path $template

        $draft.Block[0].Where | Should -Be @('Decision')
        # Item 10 has no decision: there is no item 3 for it, and so no stand-in.
        $draft.Parent | Should -Be @('3')
        $draft.Row.Count | Should -Be 3
    }

    It 'says which texts the document counts as no value' {
        $template = New-TestTemplate -Line 'Note|{{#empty n/a}}', 'Note|{{#each row}}', 'Note|{{Subject}}', 'Note|{{/each}}'

        (Get-SpoTemplateDraft -Library Duties -Path $template).Empty | Should -Be @('n/a')
        (Get-SpoTemplateDraft -Library Duties -Path $script:Template).Empty | Should -BeNullOrEmpty
    }

    It 'says that a column the document leaves out is not in the view, and goes on' {
        $template = New-TestTemplate -Line 'Note|{{#without Nobody, Not shown, Notes}}', 'Note|{{#each row}}', 'Note|{{Subject}}', 'Note|{{/each}}'

        $draft = Get-SpoTemplateDraft -Library Duties -Path $template

        $draft.Absent | Should -Be @('Nobody', 'Not shown')
        $draft.LeftOut | Should -Be @('Notes')
    }

    It 'reads a column the document names and the view does not show' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Not shown}}', 'Note|{{/each}}'

        $draft = Get-SpoTemplateDraft -Library Duties -Path $template

        $draft.Read | Should -Contain 'Hidden'
        Should -Invoke -ModuleName Office365Tools Read-SpoListRow -ParameterFilter { $Also -contains 'Hidden' }
    }

    It 'stops before reading the rows, naming the view''s columns, for a name no column has' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Titel}}', 'Note|{{/each}}'

        { Get-SpoTemplateDraft -Library Duties -Path $template } |
            Should -Throw -ExpectedMessage '*no column for: Titel. The columns of the view are: Item no., Subject, Notes*'
        Should -Invoke -ModuleName Office365Tools Read-SpoListRow -Times 0 -Exactly
    }

    It 'stops for a document without a block' {
        $template = New-TestTemplate -Line 'Note|{{Subject}}'

        { Get-SpoTemplateDraft -Library Duties -Path $template } | Should -Throw -ExpectedMessage '*no block for the rows*'
    }

    It 'warns about rows without a number' {
        $global:WordRows = @($script:Rows) + [pscustomobject]@{ Nr = ''; Title = 'Loose' }

        $draft = Get-SpoTemplateDraft -Library Duties -Path $script:Template

        $draft.Warning | Should -Be @("1 row(s) have no number in 'Item no.'; they come after the numbered ones.")
    }
}

Describe 'Export-SpoTemplateDocument' {

    BeforeEach {
        Get-TestList
        $global:WordRows = $script:Rows
        $global:WordDocument = $null
        $global:WordCells = @()
        Mock -ModuleName Office365Tools Convert-SpoWordToPdf {
            $global:WordDocument = @{ Name = Split-Path -Leaf $DocumentPath; Folder = Split-Path -Parent $DocumentPath }
            Set-Content -LiteralPath $PdfPath -Value 'pdf'
        }
        Mock -ModuleName Office365Tools Test-SpoPdfContent { $global:WordCells = @($Cell) }
        Mock -ModuleName Office365Tools ConvertFrom-SpoPdfText { [pscustomobject]@{ PageCount = 2 } }
        $script:Filled = New-SpoTemplateDocument -TemplatePath $script:Template -Path (Join-Path $script:Folder "$([guid]::NewGuid().ToString('N'))/Minutes.docx")
        $script:Draft = Get-SpoTemplateDraft -Library Duties -Path $script:Filled
        $script:Out = Split-Path -Parent $script:Filled
    }

    AfterAll {
        Remove-Variable -Name WordDocument, WordCells -Scope Global -ErrorAction SilentlyContinue
    }

    It 'names the PDF after the document, and adds the time to a name taken' {
        $first = Export-SpoTemplateDocument -Draft $script:Draft -Folder $script:Out -SkipVerification
        $second = Export-SpoTemplateDocument -Draft $script:Draft -Folder $script:Out -SkipVerification

        Split-Path -Leaf $first.Path | Should -Be 'Minutes.pdf'
        Split-Path -Leaf $second.Path | Should -Match '^Minutes-\d{6}\.pdf$'
        $global:WordDocument.Name | Should -Match '^Minutes-\d{6}\.docx$'
        Test-Path -LiteralPath $global:WordDocument.Folder | Should -BeFalse
    }

    It 'keeps the filled copy when asked, and changes neither the document nor a file there' {
        $before = (Get-FileHash -LiteralPath $script:Filled).Hash

        $first = Export-SpoTemplateDocument -Draft $script:Draft -Folder $script:Out -KeepDocument
        $second = Export-SpoTemplateDocument -Draft $script:Draft -Path $first.Path -KeepDocument

        (Get-FileHash -LiteralPath $script:Filled).Hash | Should -Be $before
        Split-Path -Leaf $first.DocumentPath | Should -Be 'Minutes (filled).docx'
        Split-Path -Leaf $second.DocumentPath | Should -Match '^Minutes \(filled\)-\d{6}\.docx$'
        Get-TestWordParagraph -Path $first.DocumentPath | Should -Contain 'Head1|Party'
        (Export-SpoTemplateDocument -Draft $script:Draft -Path $first.Path).DocumentPath | Should -BeNullOrEmpty
    }

    It 'searches the PDF for every value of the list, allowing for hyphenation' {
        $result = Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Out 'a.pdf') -DateFormat 'dd.MM.yyyy' -ParentTitle @{ '3' = 'Finance' }

        $result.Verified | Should -BeTrue
        $result.PageCount | Should -Be 2
        foreach ($value in '10', 'Last', 'after two', '3.1', 'Invoice', 'All good', 'Second', 'Paid', 'Alex Example',
            '2', 'Party', 'open', 'Yes', 'Pat Example', 'M-7', '19.11.2026', 'Finance') {
            $global:WordCells.Text | Should -Contain $value
        }
        Should -Invoke -ModuleName Office365Tools Test-SpoPdfContent -ParameterFilter { $AllowHyphenation }
    }

    It 'warns about what goes below, other numbers and fields left empty' {
        $result = Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Out 'w.pdf')

        $result.Warning | Should -Be @(
            'The document names these columns nowhere; their values are below each item: Day'
            'The list numbers an item 10, which the document numbers 4.'
            'These fields of the document are not filled in: Room'
        )
    }

    It 'says of a value that is not in the PDF what it is, where, and the page of its item' {
        Mock -ModuleName Office365Tools Get-PnPProperty { '/sites/team/Lists/Duties/DispForm.aspx' }
        InModuleScope Office365Tools { $script:O365State.SiteUrl = 'https://contoso.sharepoint.com/sites/team' }
        try {
            $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{#if Decision}}', 'Reference|{{Owner}}',
            'Note|{{/if}}', 'Note|{{/each}}', 'Note|{{#each row; only where Extra}}', 'Reference|{{Owner}}', 'Note|{{/each}}',
            'Note|{{#without Nr, Notes, Decision, Meeting, Extra, Day}}'
            $row = $script:Rows[1].PSObject.Copy()
            $row.Decision = ''
            $row | Add-Member -NotePropertyName ID -NotePropertyValue 42
            $global:WordRows = @($row)
            $filled = New-SpoTemplateDocument -TemplatePath $template -Path (Join-Path $script:Out 'lost.docx')

            $draft = Get-SpoTemplateDraft -Library Duties -Path $filled
            $result = Export-SpoTemplateDocument -Draft $draft -Path (Join-Path $script:Out 'lost.pdf')

            $draft.ItemLink | Should -Be 'https://contoso.sharepoint.com/sites/team/Lists/Duties/DispForm.aspx?ID={ID}'
            $finding = @($result.Finding | Where-Object RuleId -EQ 'Word.NotWritten')
            $finding.Count | Should -Be 1
            $finding[0].Message | Should -Be "Row 1 (Invoice): 'Owner' = 'Alex Example' is not in the document, so not in the PDF."
            $finding[0].Detail.Url | Should -Be 'https://contoso.sharepoint.com/sites/team/Lists/Duties/DispForm.aspx?ID=42'
            $result.Verified | Should -BeFalse
        }
        finally { InModuleScope Office365Tools { $script:O365State.SiteUrl = $null } }
    }

    It 'says what it can of a value that is not in the PDF where no site address or item number is known' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{#if Decision}}', 'Reference|{{Owner}}',
        'Note|{{/if}}', 'Note|{{/each}}', 'Note|{{#each row; only where Extra}}', 'Reference|{{Owner}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Notes, Decision, Meeting, Extra, Day}}'
        $row = $script:Rows[1].PSObject.Copy()
        $row.Decision = ''
        $global:WordRows = @($row)
        $filled = New-SpoTemplateDocument -TemplatePath $template -Path (Join-Path $script:Out 'nolink.docx')

        $result = Export-SpoTemplateDocument -Draft (Get-SpoTemplateDraft -Library Duties -Path $filled) -Path (Join-Path $script:Out 'nolink.pdf')

        $finding = @($result.Finding | Where-Object RuleId -EQ 'Word.NotWritten')[0]
        $finding.Message | Should -BeLike "Row 1 (Invoice): 'Owner' = 'Alex Example'*"
        $finding.Detail.Url | Should -BeNullOrEmpty
    }

    It 'asks the PDF check for the links the document holds' {
        $template = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Extra}}', 'Note|{{/each}}',
        'Note|{{#without Nr, Title, Notes, Decision, Owner, Meeting, Day}}'
        $row = $script:Rows[0].PSObject.Copy()
        $row.Extra = [pscustomobject]@{ Url = 'https://example.org/plan'; Description = 'The plan' }
        $global:WordRows = @($row)
        $global:WordLinks = @()
        Mock -ModuleName Office365Tools Test-SpoPdfContent { $global:WordLinks = @($Link) }
        $filled = New-SpoTemplateDocument -TemplatePath $template -Path (Join-Path $script:Out 'links.docx')

        $null = Export-SpoTemplateDocument -Draft (Get-SpoTemplateDraft -Library Duties -Path $filled) -Path (Join-Path $script:Out 'links.pdf')

        @($global:WordLinks.Href) | Should -Be @('https://example.org/plan')
        Remove-Variable -Name WordLinks -Scope Global -ErrorAction SilentlyContinue
    }

    It 'asks for no link where the document holds none' {
        $global:WordLinks = @('none')
        Mock -ModuleName Office365Tools Test-SpoPdfContent { $global:WordLinks = @($Link) }

        $null = Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Out 'nolink.pdf')

        $global:WordLinks | Should -BeNullOrEmpty
        Remove-Variable -Name WordLinks -Scope Global -ErrorAction SilentlyContinue
    }

    It 'reports a text missing from the PDF as not verified' {
        Mock -ModuleName Office365Tools Test-SpoPdfContent { [pscustomobject]@{ Severity = 'Error'; RuleId = 'Pdf.MissingValue' } }

        (Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Out 'b.pdf')).Verified | Should -BeFalse
    }

    It 'writes what the person typed after the draft was read' {
        $changed = New-TestTemplate -Line 'Note|Typed later', 'Note|{{#each row}}', 'Head1|{{Subject}}', 'Note|{{/each}}'
        $filled = New-SpoTemplateDocument -TemplatePath $changed -Path (Join-Path $script:Out 'later.docx')
        $draft = [pscustomobject]($script:Draft.PSObject.Properties | ForEach-Object -Begin { $all = [ordered]@{} } -Process { $all[$_.Name] = $_.Value } -End { $all })
        $draft.Path = $filled

        $result = Export-SpoTemplateDocument -Draft $draft -Path (Join-Path $script:Out 'later.pdf') -KeepDocument

        Get-TestWordParagraph -Path $result.DocumentPath | Should -Contain 'Note|Typed later'
    }

    It 'stops when the document now names a column that was not read' {
        $changed = New-TestTemplate -Line 'Note|{{#each row}}', 'Note|{{Not shown}}', 'Note|{{/each}}'
        Copy-Item -LiteralPath $changed -Destination $script:Filled -Force

        { Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Out 'c.pdf') } |
            Should -Throw -ExpectedMessage '*columns that were not read: Hidden*'
    }

    It 'writes nothing under -WhatIf' {
        $pdf = Join-Path $script:Out 'whatif.pdf'

        (Export-SpoTemplateDocument -Draft $script:Draft -Path $pdf -WhatIf).Printed | Should -BeFalse
        Test-Path -LiteralPath $pdf | Should -BeFalse
        Should -Invoke -ModuleName Office365Tools Convert-SpoWordToPdf -Times 0 -Exactly
    }
}

Describe 'Handing the document to Word' {

    BeforeAll {
        $script:Docx = Join-Path $script:Folder 'in.docx'
        Set-Content -LiteralPath $script:Docx -Value 'x'
    }

    BeforeEach {
        $global:WordCalls = [System.Collections.Generic.List[string]]::new()
        $global:WordFails = $false
        Mock -ModuleName Office365Tools New-Object -ParameterFilter { $ComObject -eq 'Word.Application' } {
            $document = [pscustomobject]@{ Fields = [pscustomobject]@{}; Sections = @() }
            $document.Fields | Add-Member -MemberType ScriptMethod -Name Update -Value { $global:WordCalls.Add('update') }
            $document | Add-Member -MemberType ScriptMethod -Name ExportAsFixedFormat -Value {
                param($Target, $Format) $global:WordCalls.Add("export $Format"); Set-Content -LiteralPath $Target -Value 'pdf'
            }
            $document | Add-Member -MemberType ScriptMethod -Name Close -Value { $global:WordCalls.Add('close') }
            $word = [pscustomobject]@{ Visible = $true; DisplayAlerts = 1; AutomationSecurity = 1; Documents = [pscustomobject]@{ File = $document } }
            $word.Documents | Add-Member -MemberType ScriptMethod -Name Open -Value {
                if ($global:WordFails) { throw 'cannot open' }
                $global:WordCalls.Add('open')
                $this.File
            }
            $word | Add-Member -MemberType ScriptMethod -Name Quit -Value { $global:WordCalls.Add('quit') }
            $global:Word = $word
            $word
        }
    }

    AfterAll {
        Remove-Variable -Name Word, WordCalls, WordFails -Scope Global -ErrorAction SilentlyContinue
    }

    It 'opens it hidden with macros off, updates the fields, saves a PDF and quits' {
        InModuleScope Office365Tools -Parameters @{ Docx = $script:Docx; Pdf = (Join-Path $script:Folder 'w.pdf') } {
            param($Docx, $Pdf)
            Convert-SpoWordToPdf -DocumentPath $Docx -PdfPath $Pdf
        }

        $global:Word.Visible | Should -BeFalse
        $global:Word.AutomationSecurity | Should -Be 3
        $global:WordCalls | Should -Be @('open', 'update', 'export 17', 'close', 'quit')
    }

    It 'quits Word when the document cannot be opened' {
        $global:WordFails = $true

        { InModuleScope Office365Tools -Parameters @{ Docx = $script:Docx; Pdf = (Join-Path $script:Folder 'x.pdf') } {
                param($Docx, $Pdf) Convert-SpoWordToPdf -DocumentPath $Docx -PdfPath $Pdf } } | Should -Throw -ExpectedMessage '*cannot open*'

        $global:WordCalls | Should -Be @('quit')
    }

    It 'says that Word is needed when it cannot be started' {
        Mock -ModuleName Office365Tools New-Object -ParameterFilter { $ComObject -eq 'Word.Application' } { throw 'class not registered' }

        { InModuleScope Office365Tools -Parameters @{ Docx = $script:Docx; Pdf = (Join-Path $script:Folder 'y.pdf') } {
                param($Docx, $Pdf) Convert-SpoWordToPdf -DocumentPath $Docx -PdfPath $Pdf } } | Should -Throw -ExpectedMessage '*needs it*class not registered*'
    }
}

Describe 'A filled template through the real Word' {

    It 'makes a PDF with the real Word that holds every value' -Skip:(-not $withWord) {
        $written = Write-TestList
        $pdf = Join-Path $script:Folder 'real.pdf'
        $findings = InModuleScope Office365Tools -Parameters @{ Docx = $written.Path; Cell = $written.Cell; Pdf = $pdf } {
            param($Docx, $Cell, $Pdf)
            Convert-SpoWordToPdf -DocumentPath $Docx -PdfPath $Pdf
            Test-SpoPdfContent -Path $Pdf -Cell $Cell -AllowHyphenation -NoExternalReader
        }

        @($findings | Where-Object Severity -EQ 'Error') | Should -BeNullOrEmpty
    }
}
