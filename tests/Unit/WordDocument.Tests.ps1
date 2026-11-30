<#
    Filling a Word template from the rows of a list, and handing the result to
    Word.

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
    $script:Place = Get-SpoTemplatePlace -Path $script:Template

    $day = [datetime]::new(2026, 11, 19, 0, 0, 0, [System.DateTimeKind]::Unspecified)
    $row = {
        param($Nr, $Title, $Notes, $Outcome, $Ref, $Owner)
        [pscustomobject]@{ Nr = $Nr; Title = $Title; Notes = $Notes; Outcome = $Outcome; Ref = $Ref; Owner = $Owner; Day = $day }
    }
    # Out of order, with an item that only has a sub-item.
    $script:Rows = @(
        & $row '10' 'Last' 'after two' '' 'r10' $null
        & $row '3.1' 'Invoice' '<p>All <strong>good</strong></p><p>Second</p>' 'Paid' 'r31' ([pscustomobject]@{ LookupValue = 'Alex Example'; Email = 'a@example.org' })
        & $row '2' 'Party' 'open' '' 'r2' @([pscustomobject]@{ LookupValue = 'Pat Example'; Email = 'p@example.org' }, [pscustomobject]@{ LookupValue = 'Alex Example'; Email = 'a@example.org' })
    )

    # The mapping the tests fill the template with: the body repeats its lines 6
    # to 12 for the rows and line 5 for typed entries, line 2 is asked for, and
    # the list on top and the table repeat as well.
    function Get-TestMapping {
        $column = { param($Index, $Name) @{ Index = $Index; Source = 'Column'; Column = $Name } }
        $section = @{}
        foreach ($entry in $script:Place.Section) { $section[$entry.Name] = $entry.Fingerprint }
        @{
            DateFormat = 'dd.MM.yyyy'
            FileName   = '{Day} {template} {Place}'
            Field      = @(
                @{ Name = 'Readers'; Source = 'Ask' }
                @{ Name = 'Day'; Source = 'Column'; Column = 'Day' }
                @{ Name = 'Place'; Source = 'Ask' }
                @{ Name = 'Room'; Source = 'Column'; Column = 'Title'; Confirm = $true }
                @{ Name = 'Inner'; Source = 'Keep' }
            )
            Section    = @(
                @{
                    Name = 'Overview'; Fingerprint = $section.Overview
                    Block = @(@{
                            First = 2; Last = 3; Source = 'Rows'; LevelBy = 'Nr'
                            Line = @(
                                @{ Index = 2; Part = @(& $column 1 'Title') }
                                @{ Index = 3; Part = @(& $column 1 'Title') }
                            )
                        })
                }
                @{
                    Name = 'Body'; Fingerprint = $section.Body; Ask = @(2, 3)
                    Block = @(
                        @{
                            First = 6; Last = 12; Source = 'Rows'; LevelBy = 'Nr'
                            Line = @(
                                @{ Index = 6; Part = @(& $column 1 'Title') }
                                @{ Index = 7; Part = @(& $column 1 'Notes') }
                                @{ Index = 8; Part = @(& $column 1 'Outcome') }
                                @{ Index = 9; Part = @((& $column 1 'Ref'), (& $column 2 'Owner')) }
                                @{ Index = 10; Part = @(& $column 1 'Title') }
                                @{ Index = 11; Part = @(& $column 1 'Notes') }
                                @{ Index = 12; Part = @((& $column 1 'Ref'), (& $column 2 'Owner')) }
                            )
                        }
                        @{
                            First = 5; Last = 5; Source = 'Typed'
                            Line = @(@{ Index = 5; Part = @(@{ Index = 3; Source = 'Ask' }, @{ Index = 4; Source = 'Ask' }) })
                        }
                    )
                }
                @{
                    Name = 'Rows'; Fingerprint = $section.Rows
                    Block = @(@{
                            First = 1; Last = 1; Source = 'Rows'; SortBy = @('Nr')
                            Line = @(@{ Index = 1; Part = @((& $column 1 'Nr'), (& $column 2 'Notes'), @{ Index = 3; Source = 'Empty' }) })
                        })
                }
            )
        }
    }

    function Get-TestList {
        Mock -ModuleName Office365Tools Resolve-SpoListSelection {
            [pscustomobject]@{
                List = [pscustomobject]@{ Title = 'Duties' }; ViewTitle = $View; ViewQuery = ''
                Column = @('Nr', 'Title', 'Notes', 'Outcome', 'Ref', 'Owner', 'Day'); Header = @{ Nr = 'Item no.' }; RichText = @('Notes')
            }
        }
        Mock -ModuleName Office365Tools Read-SpoListRow { $global:WordRows }
        Mock -ModuleName Office365Tools Write-O365Log {}
    }
}

AfterAll {
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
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

Describe 'The lines of a block, level by level' {

    It 'starts a level at each heading level, and what stands before belongs to the first' {
        InModuleScope Office365Tools {
            $line = { param($Index, $Level) [pscustomobject]@{ Index = $Index; Level = $Level; ListLevel = $null; Text = 'x' } }

            $segments = @(Get-SpoBlockSegment -Line (& $line 3 $null), (& $line 4 2), (& $line 5 $null), (& $line 6 3))

            @($segments | ForEach-Object { "$($_.Number): $($_.Index -join ',')" }) | Should -Be @('1: 3,4,5', '2: 6')
        }
    }

    It 'takes the levels of a numbered list when there are no headings, and one level otherwise' {
        InModuleScope Office365Tools {
            $line = { param($Index, $ListLevel) [pscustomobject]@{ Index = $Index; Level = $null; ListLevel = $ListLevel; Text = 'x' } }

            @(Get-SpoBlockSegment -Line (& $line 1 1), (& $line 2 2)).Count | Should -Be 2
            @(Get-SpoBlockSegment -Line (& $line 1 1), (& $line 2 $null)).Count | Should -Be 1
            @(Get-SpoBlockSegment -Line (& $line 1 $null), (& $line 2 $null) -Level @([pscustomobject]@{ Number = 1; Line = 1 }, [pscustomobject]@{ Number = 2; Line = 2 })).Count | Should -Be 2
        }
    }

    It 'lends a level the line for a column only another level shows, where it stands there' {
        InModuleScope Office365Tools {
            $mapped = @{}
            $spec = { param($Name) [pscustomobject]@{ AsIs = $false; Part = @([pscustomobject]@{ Source = 'Column'; Column = $Name }) } }
            $mapped[1] = & $spec 'Title'; $mapped[2] = & $spec 'Decision'; $mapped[3] = & $spec 'Owner'
            $mapped[4] = & $spec 'Title'; $mapped[5] = & $spec 'Owner'
            $segments = @(
                [pscustomobject]@{ Number = 1; Start = 1; Index = @(1, 2, 3) }
                [pscustomobject]@{ Number = 2; Start = 4; Index = @(4, 5) }
            )

            Get-SpoLevelLine -Segment $segments -Number 2 -Mapped $mapped | Should -Be @(4, 2, 5)
            Get-SpoLevelLine -Segment $segments -Number 1 -Mapped $mapped | Should -Be @(1, 2, 3)
        }
    }

    It 'orders the rows by their number and stands in for an item that only has sub-items' {
        InModuleScope Office365Tools -Parameters @{ Rows = $script:Rows } {
            param($Rows)
            $block = [pscustomobject]@{ SortBy = @(); LevelBy = 'Nr' }

            $planned = @(Get-SpoBlockRow -Row $Rows -Block $block -Deepest 2)

            @($planned | ForEach-Object { "$($_.Number)/$($_.Level)/$([bool]$_.Row)" }) |
                Should -Be @('2/1/True', '3/1/False', '3.1/2/True', '10/1/True')
        }
    }
}

Describe 'Get-SpoTemplateDraft' {

    BeforeEach {
        Get-TestList
        $global:WordRows = $script:Rows
    }

    It 'asks what the mapping asks, with what the template says and the list proposes' {
        $draft = Get-SpoTemplateDraft -Library Duties -View Now -TemplatePath $script:Template -Mapping (Get-TestMapping)

        $draft.RowCount | Should -Be 3
        $draft.Question.Id | Should -Be @(
            'Field|Readers', 'Field|Place', 'Field|Room', 'Parent|Overview|2|3',
            'Line|Body|2|1', 'Line|Body|3|1', 'Line|Body|3|2', 'Parent|Body|6|3')
        $room = $draft.Question | Where-Object Id -EQ 'Field|Room'
        $room.Default | Should -Be 'Click to enter'
        $room.Value | Should -Be "Last`nInvoice`nParty"
        ($draft.Question | Where-Object Id -EQ 'Line|Body|3|2').Label | Should -Be 'Body, under 1. Opening, part 2'
        $draft.Entry.Id | Should -Be @('Body|5')
        $draft.Entry[0].Part.Key | Should -Be @('5.3', '5.4')
        $draft.Entry[0].Part.Default | Should -Be @('00/00', 'TASK')
    }

    It 'stops, saying why, for a mapping that no longer fits, before it reads any item' {
        $mapping = Get-TestMapping
        $mapping.Field[1].Column = 'Gone'

        { Get-SpoTemplateDraft -Library Duties -TemplatePath $script:Template -Mapping $mapping } |
            Should -Throw -ExpectedMessage "*no longer fits*'Gone'*"
        Should -Invoke -ModuleName Office365Tools Read-SpoListRow -Times 0 -Exactly
    }

    It 'warns about rows without a number' {
        $global:WordRows = @($script:Rows) + [pscustomobject]@{ Nr = ''; Title = 'None'; Notes = ''; Outcome = ''; Ref = ''; Owner = $null; Day = $null }

        $draft = Get-SpoTemplateDraft -Library Duties -TemplatePath $script:Template -Mapping (Get-TestMapping)

        $draft.Warning | Should -Be @("1 row(s) have no number in 'Item no.'; they come after the numbered ones.")
    }

    It 'takes the mapping from a file' {
        $file = Export-SpoTemplateMapping -Mapping (Get-TestMapping) -Path (Join-Path $script:Folder 'letter.xml')

        (Get-SpoTemplateDraft -Library Duties -TemplatePath $script:Template -Mapping $file).Entry.Id | Should -Be @('Body|5')
    }
}

Describe 'Writing the list into the template' {

    BeforeAll {
        $script:Written = Join-Path $script:Folder 'written.docx'
        $answer = @{
            'Field|Readers'   = "- Pat Example`n- Alex Example"
            'Field|Place'     = 'Bern'
            'Line|Body|2|1'   = 'Hello'
            'Line|Body|3|2'   = 'Chair'
            'Parent|Body|6|3' = 'Finance'
        }
        $entry = @{ 'Body|5' = @(
                @{ '5.3' = '26/1'; '5.4' = 'Order chairs' }
                @{ '5.3' = '26/2'; '5.4' = '' }
            )
        }
        $script:Result = InModuleScope Office365Tools -Parameters @{
            Template = $script:Template; Mapping = (Get-TestMapping); Rows = $script:Rows; Answer = $answer; Entry = $entry; Path = $script:Written
        } {
            param($Template, $Mapping, $Rows, $Answer, $Entry, $Path)
            Write-SpoWordDocument -Template (Read-SpoWordTemplate -Path $Template) -Mapping (ConvertTo-SpoTemplateMapping $Mapping) `
                -Row $Rows -RichText 'Notes' -Answer $Answer -Entry $Entry -Path $Path
        }
        $script:Lines = @(Get-TestWordParagraph -Path $script:Written)
    }

    It 'writes the rows level by level where the block stood, between the fixed lines' {
        $from = [array]::IndexOf($script:Lines, 'Head1|Done earlier')
        $to = [array]::IndexOf($script:Lines, 'Head1|Closing')

        $script:Lines[$from..($to - 1)] | Should -Be @(
            'Head1|Done earlier'
            'Reference|+>done>26/1>Order chairs'
            'Reference|+>done>26/2>'
            'Head1|Party', 'Note|open', 'Reference|r2>Pat Example/Alex Example'
            'Head1|Finance'
            # A sub-item has no line for the outcome: it borrows the item's.
            'Head2|Invoice', 'Note|All good', 'Note|Second', 'Marked|Paid', 'Reference|r31>Alex Example'
            'Head1|Last', 'Note|after two', 'Reference|r10>')
    }

    It 'fills the lines asked for and keeps the rest of the template' {
        $script:Lines | Should -Contain 'Note|Hello'
        $script:Lines | Should -Contain 'Reference|ref>Chair'
        $script:Lines | Should -Contain 'Head1|Opening'
        $script:Lines | Should -Contain 'Note|none'
        $script:Lines | Should -Contain 'Reference|00/00>TASK> OWNER'
        $script:Lines | Should -Not -Contain 'Head1|ITEM'
    }

    It 'writes a list level by level, and a title for the stand-in nobody named' {
        @($script:Lines | Where-Object { $_ -like 'List*' }) | Should -Be @(
            'List1|Opening', 'List1|Party', "List1|$([char]0x2026)", 'List2|Invoice', 'List1|Last', 'List1|Closing')
    }

    It 'repeats a table row for each row, keeping the paragraphs of rich text in the cell' {
        $from = [array]::IndexOf($script:Lines, 'Normal|Owner') + 1

        $script:Lines[$from..($from + 9)] | Should -Be @(
            'Normal|2', 'Normal|open', 'Normal|'
            'Normal|3.1', 'Normal|All good', 'Normal|Second', 'Normal|'
            'Normal|10', 'Normal|after two', 'Normal|')
    }

    It 'fills every place of a field, in the header too' {
        $script:Lines | Should -Contain 'Normal|- Pat Example/- Alex Example' -Because 'a block control keeps one paragraph'
        $script:Lines | Should -Contain '|19.11.2026'
        $script:Lines | Should -Contain '|In Bern'
        Get-TestWordParagraph -Path $script:Written -Name 'word/header1.xml' | Should -Be @('|Letter from Bern')
        $script:Lines | Should -Contain '|inner'
    }

    It 'makes a field it filled an ordinary one: no placeholder, no data binding' {
        $xml = Get-TestWordPart -Path $script:Written

        $xml | Should -Not -Match 'showingPlcHdr|dataBinding|PlaceholderText'
        $xml | Should -Match '<w:rPr><w:b ?/></w:rPr><w:t xml:space="preserve">Bern</w:t>'
    }

    It 'saves a document, not a template, that keeps its bookmarks' {
        $types = Get-TestWordPart -Path $script:Written -Name '[Content_Types].xml'
        $xml = Get-TestWordPart -Path $script:Written

        $types | Should -Match 'wordprocessingml\.document\.main'
        $types | Should -Not -Match 'template\.main'
        { [xml]$xml } | Should -Not -Throw
        foreach ($name in 'Overview', 'Body', 'Rows', 'Annex') {
            @([regex]::Matches($xml, "w:name=""$name""")).Count | Should -Be 1
        }
        # The bookmarks still span what was written, so the places are found again.
        (Get-SpoTemplatePlace -Path $script:Written).Section.Name | Should -Be @('Overview', 'Body', 'Rows', 'Annex')
    }

    It 'hands back every written text for the check of the PDF' {
        foreach ($expected in 'Finance', 'All good', 'Second', 'r31', 'Pat Example', 'Order chairs', 'Hello', 'Bern', '19.11.2026') {
            $script:Result.Cell.Text | Should -Contain $expected
        }
    }

    It 'says where Word numbers an item otherwise than the list does' {
        # Two fixed headings come before the rows, so Word starts them at 3.
        @($script:Result.Numbering | ForEach-Object { "$($_.List) -> $($_.Document)" }) |
            Should -Be @('2 -> 3', '3 -> 4', '3.1 -> 4.1', '10 -> 5')
    }

    It 'leaves nothing of a block that has no row and no entry' {
        $path = Join-Path $script:Folder 'empty.docx'
        InModuleScope Office365Tools -Parameters @{ Template = $script:Template; Mapping = (Get-TestMapping); Path = $path } {
            param($Template, $Mapping, $Path)
            $null = Write-SpoWordDocument -Template (Read-SpoWordTemplate -Path $Template) -Mapping (ConvertTo-SpoTemplateMapping $Mapping) -Path $Path
        }
        $lines = @(Get-TestWordParagraph -Path $path)

        $lines | Should -Not -Contain 'Reference|+>done>00/00>TASK'
        $lines | Should -Not -Contain 'Head1|ITEM'
        $lines | Should -Contain 'Note|Welcome text'
        { [xml](Get-TestWordPart -Path $path) } | Should -Not -Throw
    }
}

Describe 'Everything the list holds is in the document' {

    BeforeAll {
        # Every value of every row, as a person would look for it.
        $script:Held = @{
            Title   = 'Last', 'Invoice', 'Party'
            Notes   = 'after two', 'All good', 'Second', 'open'
            Outcome = , 'Paid'
            Ref     = 'r10', 'r31', 'r2'
            Owner   = 'Alex Example', 'Pat Example'
            Day     = , '19.11.2026'
        }
    }

    BeforeEach {
        Get-TestList
        $global:WordRows = $script:Rows
        $global:WordCell = $null
        Mock -ModuleName Office365Tools Convert-SpoWordToPdf { Set-Content -LiteralPath $PdfPath -Value 'pdf' }
        Mock -ModuleName Office365Tools Test-SpoPdfContent { $global:WordCell = $Cell }
        Mock -ModuleName Office365Tools ConvertFrom-SpoPdfText { [pscustomobject]@{ PageCount = 1 } }

        function Export-Held {
            param($Mapping)
            $draft = Get-SpoTemplateDraft -Library Duties -TemplatePath $script:Template -Mapping $Mapping
            Export-SpoTemplateDocument -Draft $draft -Path (Join-Path $script:Folder "held-$([guid]::NewGuid().ToString('N')).pdf") -KeepDocument
        }
    }

    AfterAll {
        Remove-Variable -Name WordCell -Scope Global -ErrorAction SilentlyContinue
    }

    It 'holds every value of every row when <What>' -ForEach @(
        @{ What = 'the mapping places nothing'; Places = @() }
        @{ What = 'only the title has a place'; Places = @('Title') }
        @{ What = 'most columns have a place'; Places = @('Title', 'Notes', 'Ref', 'Owner') }
    ) {
        $mapping = @{ DateFormat = 'dd.MM.yyyy' }
        if ($Places.Count -gt 0) {
            $body = (Get-SpoTemplatePlace -Path $script:Template).Section | Where-Object Name -EQ 'Body'
            $at = @{ Title = 6, 1; Notes = 7, 1; Ref = 9, 1; Owner = 9, 2 }
            $lines = foreach ($line in ($Places | ForEach-Object { $at[$_][0] } | Sort-Object -Unique)) {
                @{
                    Index = $line
                    Part  = @($Places | Where-Object { $at[$_][0] -eq $line } | ForEach-Object { @{ Index = $at[$_][1]; Source = 'Column'; Column = $_ } })
                }
            }
            $mapping.Section = @(@{ Name = 'Body'; Fingerprint = $body.Fingerprint; Block = @(@{ First = 6; Last = 9; Source = 'Rows'; Line = @($lines) }) })
        }

        $result = Export-Held -Mapping $mapping

        $text = @(Get-TestWordParagraph -Path $result.DocumentPath) -join "`n"
        foreach ($column in $script:Held.Keys) {
            foreach ($value in $script:Held[$column]) {
                $text.Contains($value) | Should -BeTrue -Because "'$value' of the column $column is in the list"
                # The PDF is searched for it too, whoever wrote it there.
                @($global:WordCell.Text) -like "*$value*" | Should -Not -BeNullOrEmpty -Because "'$value' has to be checked"
            }
        }
        foreach ($number in '2', '3.1', '10') {
            $text | Should -Match "Item no\.: $([regex]::Escape($number))"
        }
    }

    It 'puts a column without a place below its own item, under the column''s name' {
        $body = (Get-SpoTemplatePlace -Path $script:Template).Section | Where-Object Name -EQ 'Body'
        $mapping = @{ DateFormat = 'dd.MM.yyyy'; Section = @(@{
                    Name = 'Body'; Fingerprint = $body.Fingerprint
                    Block = @(@{ First = 6; Last = 9; Source = 'Rows'; SortBy = @('Nr'); Line = @(@{ Index = 6; Part = @(@{ Index = 1; Source = 'Column'; Column = 'Title' }) }) })
                })
            LeftOut = @('Notes', 'Outcome', 'Owner', 'Day')
        }

        $result = Export-Held -Mapping $mapping

        $lines = @(Get-TestWordParagraph -Path $result.DocumentPath)
        $from = [array]::IndexOf($lines, 'Head1|Party')
        $lines[$from..($from + 5)] | Should -Be @(
            'Head1|Party', 'Note|Item no.: 2', 'Note|Ref: r2'
            'Head1|Invoice', 'Note|Item no.: 3.1', 'Note|Ref: r31')
        $result.Warning -join ' ' | Should -BeLike "*Item no., Ref*"
    }

    It 'neither writes nor looks for a column that was left out' {
        $result = Export-Held -Mapping @{ LeftOut = @('Ref', 'Owner') }

        $text = @(Get-TestWordParagraph -Path $result.DocumentPath) -join "`n"
        $text | Should -Not -Match 'r31|Alex Example'
        $text | Should -Match 'Invoice'
        @($global:WordCell | Where-Object { $_.Column -in 'Ref', 'Owner' }) | Should -BeNullOrEmpty
    }

    It 'reports a value of the list that is not in the PDF' {
        Mock -ModuleName Office365Tools Test-SpoPdfContent {
            @($Cell | Where-Object { $_.Text -eq 'Invoice' }) | Select-Object -First 1 | ForEach-Object {
                [pscustomobject]@{ Severity = 'Error'; RuleId = 'Pdf.MissingValue'; Message = "missing $($_.Column)" }
            }
        }

        $result = Export-Held -Mapping @{}

        $result.Verified | Should -BeFalse
    }
}

Describe 'The name of the document' {

    It 'fills the pattern, and keeps out what a file name cannot hold' {
        InModuleScope Office365Tools {
            $value = @{ Day = "19/11`nmore"; Place = 'Bern: east' }

            Get-SpoWordFileName -Pattern '{Day} {template} {Place}{Nothing}' -TemplatePath 'C:\x\Letter.dotx' -Value $value |
                Should -Be '19-11 Letter Bern- east'
            Get-SpoWordFileName -Pattern '{today:yyyy}' -TemplatePath 'C:\x\Letter.dotx' | Should -Be (Get-Date -Format 'yyyy')
            Get-SpoWordFileName -Pattern '{Nothing}' -TemplatePath 'C:\x\Letter.dotx' | Should -Be 'Letter'
        }
    }
}

Describe 'Export-SpoTemplateDocument' {

    BeforeEach {
        Get-TestList
        $global:WordRows = $script:Rows
        Mock -ModuleName Office365Tools Convert-SpoWordToPdf {
            $global:WordDocument = @{ Name = Split-Path -Leaf $DocumentPath; Folder = Split-Path -Parent $DocumentPath }
            Set-Content -LiteralPath $PdfPath -Value 'pdf'
        }
        Mock -ModuleName Office365Tools Test-SpoPdfContent {}
        Mock -ModuleName Office365Tools ConvertFrom-SpoPdfText { [pscustomobject]@{ PageCount = 2 } }
        $script:Draft = Get-SpoTemplateDraft -Library Duties -TemplatePath $script:Template -Mapping (Get-TestMapping)
    }

    AfterAll {
        Remove-Variable -Name WordDocument -Scope Global -ErrorAction SilentlyContinue
    }

    It 'names the Word file after the PDF, and removes it unless it is to be kept' {
        $pdf = Join-Path $script:Folder 'a letter.pdf'

        $result = Export-SpoTemplateDocument -Draft $script:Draft -Path $pdf

        $global:WordDocument.Name | Should -Be 'a letter.docx'
        Test-Path -LiteralPath $global:WordDocument.Folder | Should -BeFalse
        $result.Verified | Should -BeTrue
        $result.PageCount | Should -Be 2
        $result.DocumentPath | Should -BeNullOrEmpty
        (Export-SpoTemplateDocument -Draft $script:Draft -Path $pdf -KeepDocument).DocumentPath | Should -Exist
        Should -Invoke -ModuleName Office365Tools Test-SpoPdfContent -ParameterFilter { $AllowHyphenation }
    }

    It 'names the file by the pattern in a folder, and adds the time to a name taken' {
        $out = Join-Path $script:Folder 'named'

        $first = Export-SpoTemplateDocument -Draft $script:Draft -Folder $out -Answer @{ 'Field|Place' = 'Bern' } -SkipVerification
        $second = Export-SpoTemplateDocument -Draft $script:Draft -Folder $out -Answer @{ 'Field|Place' = 'Bern' } -SkipVerification

        Split-Path -Leaf $first.Path | Should -Be '19.11.2026 Letter Bern.pdf'
        Split-Path -Leaf $second.Path | Should -Match '^19\.11\.2026 Letter Bern-\d{6}\.pdf$'
    }

    It 'can be run twice from one draft, and writes the same both times' {
        $one = Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Folder 'one.pdf') -KeepDocument
        $two = Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Folder 'two.pdf') -KeepDocument

        Get-TestWordParagraph -Path $two.DocumentPath | Should -Be (Get-TestWordParagraph -Path $one.DocumentPath)
    }

    It 'reports a text missing from the PDF as not verified' {
        Mock -ModuleName Office365Tools Test-SpoPdfContent { [pscustomobject]@{ Severity = 'Error'; RuleId = 'Pdf.MissingValue' } }

        (Export-SpoTemplateDocument -Draft $script:Draft -Path (Join-Path $script:Folder 'b.pdf')).Verified | Should -BeFalse
    }

    It 'writes nothing under -WhatIf' {
        $pdf = Join-Path $script:Folder 'whatif.pdf'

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

    It 'makes a PDF with the real Word that holds every text' -Skip:(-not $withWord) {
        $pdf = Join-Path $script:Folder 'real.pdf'
        $findings = InModuleScope Office365Tools -Parameters @{
            Template = $script:Template; Mapping = (Get-TestMapping); Rows = $script:Rows; Pdf = $pdf; Folder = $script:Folder
        } {
            param($Template, $Mapping, $Rows, $Pdf, $Folder)
            $columns = 'Nr', 'Title', 'Notes', 'Outcome', 'Ref', 'Owner', 'Day'
            $wanted = ConvertTo-SpoTemplateMapping $Mapping
            # Without a place of their own for Outcome and Day: below the items.
            $wanted.Section[1].Block[0].Line = @($wanted.Section[1].Block[0].Line | Where-Object { $_.Index -ne 8 })
            $written = Write-SpoWordDocument -Template (Read-SpoWordTemplate -Path $Template) -Mapping $wanted `
                -Row $Rows -RichText 'Notes' -Column $columns -Answer @{ 'Field|Place' = 'Bern' } -Path (Join-Path $Folder 'real.docx')
            Convert-SpoWordToPdf -DocumentPath $written.Path -PdfPath $Pdf
            $cells = @(Get-SpoWordExpectedCell -Row $Rows -Column $columns -RichText 'Notes' -DateFormat $wanted.DateFormat) + @($written.Cell)
            Test-SpoPdfContent -Path $Pdf -Cell $cells -AllowHyphenation -NoExternalReader
        }

        @($findings | Where-Object Severity -EQ 'Error') | Should -BeNullOrEmpty
    }
}
