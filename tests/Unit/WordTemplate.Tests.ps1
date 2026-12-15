<#
    Reading the placeholders of a Word template, making a document from one, and
    fetching one from SharePoint.

    No tenant and no Word are needed: the files are built by
    WordTemplate.Stubs.ps1 and the PnP commands are mocked.
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSAvoidGlobalVars', '',
    Justification = 'A mock body runs in Pester''s own scope; what it shares with the test is global and removed afterwards.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSReviewUnusedParameter', '',
    Justification = 'The stand-ins for the PnP commands declare the parameters the mocks are asked about.')]
param()

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../../src/Office365Tools/Office365Tools.psd1') -Force
    Set-O365Language -Language en -SessionOnly
    . (Join-Path $PSScriptRoot 'WordTemplate.Stubs.ps1')

    $script:Stubbed = @()
    foreach ($name in 'Get-PnPFile', 'Invoke-PnPSPRestMethod', 'Connect-PnPOnline') {
        Set-Item -Path "function:global:$name" -Value { param($Url, $Path, $FileName, [switch]$AsFile, [switch]$Force, $Connection, $ClientId, [switch]$Interactive, [switch]$ReturnConnection) }
        $script:Stubbed += $name
    }

    $script:Folder = Join-Path ([System.IO.Path]::GetTempPath()) "o365-word-test-$([guid]::NewGuid().ToString('N'))"
    New-Item -Path $script:Folder -ItemType Directory -Force | Out-Null
    $script:Template = New-TestWordTemplate -Path (Join-Path $script:Folder 'Letter.dotx')

    # The plan of a template holding the XML given.
    function Get-TestPlan {
        param([string[]]$Body, [string]$Header = '')

        $file = New-TestWordFile -Path (Join-Path $script:Folder "$([guid]::NewGuid().ToString('N')).dotx") -Body $Body -Header $Header
        InModuleScope Office365Tools -Parameters @{ File = $file } {
            param($File)
            Get-SpoWordPlan -Document (Read-SpoWordDocument -Path $File)
        }
    }
}

AfterAll {
    foreach ($name in $script:Stubbed) { Remove-Item -Path "function:global:$name" -ErrorAction SilentlyContinue }
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

Describe 'New-SpoTemplateDocument' {

    It 'makes a document that holds what the template holds' {
        $path = New-SpoTemplateDocument -TemplatePath $script:Template -Path (Join-Path $script:Folder 'new/Letter.docx')

        $path | Should -Exist
        Get-TestWordPart -Path $path -Name '[Content_Types].xml' | Should -BeLike '*wordprocessingml.document.main+xml*'
        Get-TestWordPart -Path $path | Should -Be (Get-TestWordPart -Path $script:Template)
    }

    It 'overwrites nothing' {
        $path = Join-Path $script:Folder 'taken.docx'
        Set-Content -LiteralPath $path -Value 'mine'

        { New-SpoTemplateDocument -TemplatePath $script:Template -Path $path } | Should -Throw -ExpectedMessage '*is not overwritten*'
        Get-Content -LiteralPath $path | Should -Be 'mine'
    }

    It 'wants a name ending in .docx' {
        { New-SpoTemplateDocument -TemplatePath $script:Template -Path (Join-Path $script:Folder 'x.dotx') } | Should -Throw -ExpectedMessage '*ending in .docx*'
    }

    It 'writes nothing under -WhatIf' {
        $path = Join-Path $script:Folder 'whatif.docx'

        New-SpoTemplateDocument -TemplatePath $script:Template -Path $path -WhatIf

        Test-Path -LiteralPath $path | Should -BeFalse
    }

    It 'refuses <Name>' -ForEach @(
        @{ Name = 'note.txt' }
        @{ Name = 'broken.dotx' }
    ) {
        $file = Join-Path $script:Folder $Name
        Set-Content -LiteralPath $file -Value 'x'

        { New-SpoTemplateDocument -TemplatePath $file -Path (Join-Path $script:Folder 'n.docx') } | Should -Throw -ExpectedMessage '*not a Word template*'
    }
}

Describe 'The fields of a template' {

    BeforeAll {
        $control = {
            param($Title, $Text, $Properties = '<w:text/>', $Tag = $Title)
            "<w:p><w:sdt><w:sdtPr><w:alias w:val=""$Title""/><w:tag w:val=""$Tag""/>$Properties</w:sdtPr><w:sdtContent>$(Get-TestRun $Text)</w:sdtContent></w:sdt></w:p>"
        }
        $script:Fields = New-TestWordFile -Path (Join-Path $script:Folder 'fields.dotx') -Body @(
            (Get-TestParagraph 'Minutes'),
            (& $control 'Number' 'NUMBER'),
            (& $control 'Day' 'dd.MM.yyyy' '<w:date><w:dateFormat w:val="dd.MM.yyyy"/></w:date>'),
            (& $control 'Place' 'PLACE' '<w:showingPlcHdr/><w:text/>'),
            (& $control 'Present' '- [NAME]{br}- [NAME]{br}- [NAME]' '<w:text w:multiLine="1"/>'),
            (& $control 'Mixed' '- one{br}two' '<w:text/>'),
            (& $control 'Remark' 'REMARK' ''),
            (& $control 'Choice' 'CHOOSE' '<w:dropDownList/>'),
            (& $control 'Contents' 'TOC' '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj>'),
            (& $control 'Agreed' 'X' '<w:checkbox/>'),
            (& $control '' 'NOBODY' '<w:text/>' ''),
            (& $control 'Number' 'NUMBER AGAIN'),
            '<w:p><w:sdt><w:sdtPr><w:tag w:val="OnlyTag"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>TAG</w:t></w:r></w:sdtContent></w:sdt></w:p>'
        ) -Header "<w:p><w:sdt><w:sdtPr><w:alias w:val=""Number""/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>IN THE HEADER</w:t></w:r></w:sdtContent></w:sdt></w:p>"
    }

    It 'lists what a person types into, with the kind of each and how often it stands in the document' {
        $list = @(Get-SpoTemplateField -Path $script:Fields)

        @($list | ForEach-Object { "$($_.Name)/$($_.Kind)/$($_.Count)" }) | Should -Be @(
            'Number/text/3', 'Day/date/1', 'Place/text/1', 'Present/text/1', 'Mixed/text/1', 'Remark/rich/1', 'Choice/list/1', 'OnlyTag/text/1')
        ($list | Where-Object Name -EQ 'Number').Text | Should -Be 'NUMBER'
    }

    It 'knows the lines of a field and the mark every one of them starts with' {
        $list = @(Get-SpoTemplateField -Path $script:Fields)

        ($list | Where-Object Name -EQ 'Present').Text | Should -Be "- [NAME]`n- [NAME]`n- [NAME]"
        ($list | Where-Object Name -EQ 'Present').Mark | Should -Be '- '
        ($list | Where-Object Name -EQ 'Mixed').Mark | Should -BeNullOrEmpty
        ($list | Where-Object Name -EQ 'Number').Mark | Should -BeNullOrEmpty
    }

    It 'writes into every place a field stands, lines as lines, and leaves the rest as it is' {
        $path = New-SpoTemplateDocument -TemplatePath $script:Fields -Path (Join-Path $script:Folder 'fields-filled.docx') `
            -Field @{ Number = '12'; Present = "- Pat`n- Alex"; Place = 'Town hall'; Day = '26.11.2026' }

        $after = @(Get-SpoTemplateField -Path $path)
        ($after | Where-Object Name -EQ 'Number').Text | Should -Be '12'
        ($after | Where-Object Name -EQ 'Present').Text | Should -Be "- Pat`n- Alex"
        ($after | Where-Object Name -EQ 'Place').Text | Should -Be 'Town hall'
        ($after | Where-Object Name -EQ 'Mixed').Text | Should -Be "- one`ntwo"
        Get-TestWordPart -Path $path -Name 'word/header1.xml' | Should -BeLike '*>12</w:t>*'
        Get-TestWordPart -Path $path | Should -Not -BeLike '*NUMBER AGAIN*'
        # The hint is no hint any more.
        Get-TestWordPart -Path $path | Should -Not -BeLike '*showingPlcHdr*'
    }

    It 'says which field a name is not, and makes no document' {
        $path = Join-Path $script:Folder 'fields-not.docx'

        { New-SpoTemplateDocument -TemplatePath $script:Fields -Path $path -Field @{ Nobody = 'x' } } |
            Should -Throw -ExpectedMessage '*no field called: Nobody. Its fields are: Number, Day, Place*'
        Test-Path -LiteralPath $path | Should -BeFalse
    }

    It 'lets a control go that data would write back, and the style of its hint' {
        $bound = New-TestWordFile -Path (Join-Path $script:Folder 'fields-bound.dotx') -Body @(
            '<w:p><w:sdt><w:sdtPr><w:alias w:val="Title"/><w:showingPlcHdr/><w:dataBinding w:xpath="/a" w:storeItemID="{1}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/><w:b/></w:rPr><w:t>Click</w:t></w:r></w:sdtContent></w:sdt></w:p>')

        $path = New-SpoTemplateDocument -TemplatePath $bound -Path (Join-Path $script:Folder 'fields-bound.docx') -Field @{ Title = 'Minutes' }

        $xml = Get-TestWordPart -Path $path
        $xml | Should -Not -BeLike '*dataBinding*'
        $xml | Should -Not -BeLike '*PlaceholderText*'
        $xml | Should -BeLike '*<w:b />*>Minutes</w:t>*'
    }

    It 'takes the text of a column for a field, only what follows a text if asked, and says what else is there' {
        InModuleScope Office365Tools {
            $draft = [pscustomobject]@{
                Field    = @([pscustomobject]@{ Name = 'field_3'; Heading = 'Session'; InView = $true })
                RichText = @()
                Row      = @(
                    [pscustomobject]@{ field_3 = 'S#1234' }, [pscustomobject]@{ field_3 = 'S#1234' }
                    [pscustomobject]@{ field_3 = '' }, [pscustomobject]@{ field_3 = 'S#1235' }
                )
            }

            $both = Get-SpoTemplateFieldValue -Draft $draft -Column session
            $cut = Get-SpoTemplateFieldValue -Draft $draft -Column field_3 -After '#'

            $both.Value | Should -Be 'S#1234'
            $both.Other | Should -Be @('S#1235')
            $both.Count | Should -Be 3
            $cut.Value | Should -Be '1234'
            $cut.Other | Should -Be @('1235')
            (Get-SpoTemplateFieldValue -Draft $draft -Column Session -After 'X').Value | Should -Be 'S#1234'
            { Get-SpoTemplateFieldValue -Draft $draft -Column Nobody } | Should -Throw -ExpectedMessage '*no column called: Nobody*'
            (Get-SpoTemplateFieldValue -Draft ([pscustomobject]@{ Field = $draft.Field; RichText = @(); Row = @() }) -Column Session).Value | Should -BeNullOrEmpty
        }
    }
}

Describe 'The placeholders of a template' {

    BeforeAll {
        $script:Plan = Get-TestPlan -Body (
            (Get-TestParagraph 'Dear {{ Name }}, {{Su{split}bj{split}ect}}'),
            (Get-TestParagraph '{{#each row; level from Item no.; sorted by Day, Name}}'),
            (Get-TestParagraph '{{Subject}}'),
            (Get-TestParagraph '{{/each}}'),
            (Get-TestParagraph '{{#without Created, Modified}}'),
            (Get-TestTable -Row @(, @('{{#je Zeile}}{{Nr}}', '{{Wer}}{{/je}}')))
        ) -Header 'Of {{Day:dd.MM.yyyy}}'
    }

    It 'finds nothing wrong' {
        $script:Plan.Problem | Should -BeNullOrEmpty
    }

    It 'reads a name however Word cuts it into pieces, in a header too' {
        $script:Plan.Value.Body | Should -Be @('Name', 'Subject', 'Subject', 'Nr', 'Wer', 'Day:dd.MM.yyyy')
    }

    It 'knows which values stand in which block' {
        $script:Plan.Value.Block | Should -Be @(0, 0, 1, 2, 2, 0)
    }

    It 'reads what a block says of its levels and order, and what is left out' {
        $script:Plan.Block[0].LevelBy | Should -Be 'Item no.'
        $script:Plan.Block[0].SortBy | Should -Be @('Day', 'Name')
        $script:Plan.Without | Should -Be @('Created', 'Modified')
    }

    It 'takes the rows of a table for markers in its cells' {
        InModuleScope Office365Tools -Parameters @{ Block = $script:Plan.Block[1] } {
            param($Block)
            $Block.Range.First.LocalName | Should -Be 'tr'
            [object]::ReferenceEquals($Block.Range.First, $Block.Range.Last) | Should -BeTrue
        }
    }

    It 'reads <Body>' -ForEach @(
        @{ Body = '#je Zeile, Ebene aus Kapitelnr.'; Level = 'Kapitelnr.'; Sort = @() }
        @{ Body = '#je Zeile; Ebene aus Nr.; sortiert nach Tag, Nr.'; Level = 'Nr.'; Sort = @('Tag', 'Nr.') }
        @{ Body = '#each sorted by A level from B, C'; Level = 'B, C'; Sort = @('A') }
        @{ Body = '# Each Row'; Level = ''; Sort = @() }
    ) {
        InModuleScope Office365Tools -Parameters @{ Body = $Body; Level = $Level; Sort = $Sort } {
            param($Body, $Level, $Sort)
            $read = ConvertFrom-SpoWordDirective -Body $Body
            $read.Kind | Should -Be 'Start'
            $read.LevelBy | Should -Be $Level
            @($read.SortBy) | Should -Be $Sort
        }
    }

    It 'reads the columns that have to hold a value: <Body>' -ForEach @(
        @{ Body = '#je Zeile; nur wo Anlagen'; Where = @('Anlagen') }
        @{ Body = '#each row; only where Files, Day; sorted by Day'; Where = @('Files', 'Day') }
        @{ Body = '#each row; level from No.'; Where = @() }
    ) {
        InModuleScope Office365Tools -Parameters @{ Body = $Body; Where = $Where } {
            param($Body, $Where)
            $read = ConvertFrom-SpoWordDirective -Body $Body
            $read.Kind | Should -Be 'Start'
            @($read.Where) | Should -Be $Where
        }
    }

    It 'reads <Body> as <Kind>' -ForEach @(
        @{ Body = '#wenn Beschluss'; Kind = 'If'; Condition = 'Beschluss'; Rows = $false }
        @{ Body = '# if  Decision no.'; Kind = 'If'; Condition = 'Decision no.'; Rows = $false }
        @{ Body = '#wenn Zeilen'; Kind = 'If'; Condition = 'Zeilen'; Rows = $true }
        @{ Body = '#if rows'; Kind = 'If'; Condition = 'rows'; Rows = $true }
        @{ Body = '#sonst'; Kind = 'Else'; Condition = ''; Rows = $false }
        @{ Body = '#else'; Kind = 'Else'; Condition = ''; Rows = $false }
        @{ Body = '/wenn'; Kind = 'EndIf'; Condition = ''; Rows = $false }
        @{ Body = '/if'; Kind = 'EndIf'; Condition = ''; Rows = $false }
    ) {
        InModuleScope Office365Tools -Parameters @{ Body = $Body; Kind = $Kind; Condition = $Condition; Rows = $Rows } {
            param($Body, $Kind, $Condition, $Rows)
            $read = ConvertFrom-SpoWordDirective -Body $Body
            $read.Kind | Should -Be $Kind
            $read.Condition | Should -Be $Condition
            $read.Rows | Should -Be $Rows
        }
    }

    It 'reads <Body> as a column that is <Operator> <Expected>' -ForEach @(
        @{ Body = '#wenn Spalte ist nicht n/a'; Column = 'Spalte'; Operator = 'IsNot'; Expected = 'n/a' }
        @{ Body = '#wenn Spalte ist Wert'; Column = 'Spalte'; Operator = 'Is'; Expected = 'Wert' }
        @{ Body = '#if Column is not done'; Column = 'Column'; Operator = 'IsNot'; Expected = 'done' }
        @{ Body = '#if Column is Done'; Column = 'Column'; Operator = 'Is'; Expected = 'Done' }
        @{ Body = '# if  Item no.   IS   two words '; Column = 'Item no.'; Operator = 'Is'; Expected = 'two words' }
        @{ Body = '#wenn Status ist nichts'; Column = 'Status'; Operator = 'Is'; Expected = 'nichts' }
        @{ Body = '#wenn Status ist "zwei Wörter"'; Column = 'Status'; Operator = 'Is'; Expected = 'zwei Wörter' }
        @{ Body = "#wenn Status ist nicht $([char]0x201E)offen$([char]0x201C)"; Column = 'Status'; Operator = 'IsNot'; Expected = 'offen' }
        @{ Body = '#wenn Status'; Column = 'Status'; Operator = ''; Expected = '' }
        @{ Body = '#wenn Zeilen'; Column = 'Zeilen'; Operator = ''; Expected = '' }
    ) {
        InModuleScope Office365Tools -Parameters @{ Body = $Body; Column = $Column; Operator = $Operator; Expected = $Expected } {
            param($Body, $Column, $Operator, $Expected)
            $read = ConvertFrom-SpoWordDirective -Body $Body

            $read.Kind | Should -Be 'If'
            $read.Condition | Should -Be $Column
            $read.Operator | Should -Be $Operator
            $read.Expected | Should -Be $Expected
        }
    }

    It 'reads <Body> as the texts that stand for no value' -ForEach @(
        @{ Body = '#leer n/a'; Expected = @('n/a') }
        @{ Body = '#empty n/a; none'; Expected = @('n/a', 'none') }
        @{ Body = '#empty "n/a", none'; Expected = @('n/a', 'none') }
        @{ Body = '#leer "a, b"; c'; Expected = @('a, b', 'c') }
    ) {
        InModuleScope Office365Tools -Parameters @{ Body = $Body; Expected = $Expected } {
            param($Body, $Expected)
            $read = ConvertFrom-SpoWordDirective -Body $Body

            $read.Kind | Should -Be 'Empty'
            @($read.Name) | Should -Be $Expected
        }
    }

    It 'collects the texts that stand for no value from the whole document, and takes the line away' {
        $plan = Get-TestPlan -Body (
            (Get-TestParagraph '{{#empty n/a}}'), (Get-TestParagraph '{{#each row}}'), (Get-TestParagraph '{{Subject}}'),
            (Get-TestParagraph '{{/each}}')) -Header '{{#leer none}}'

        $plan.Problem | Should -BeNullOrEmpty
        $plan.Empty | Should -Be @('n/a', 'none')
        $plan.Directive.Count | Should -Be 4
    }

    It 'keeps a condition in a block and one around a block' {
        $plan = Get-TestPlan -Body (
            (Get-TestParagraph '{{#if rows}}'),
            (Get-TestParagraph '{{#each row; only where Files}}'),
            (Get-TestParagraph '{{#if Decision}}'),
            (Get-TestParagraph '{{Decision}}'),
            (Get-TestParagraph '{{#else}}'),
            (Get-TestParagraph 'none'),
            (Get-TestParagraph '{{/if}}'),
            (Get-TestParagraph '{{/each}}'),
            (Get-TestParagraph '{{/if}}'))

        $plan.Problem | Should -BeNullOrEmpty
        $plan.Block[0].Where | Should -Be @('Files')
        # The inner condition ends first.
        @($plan.Condition | ForEach-Object { "$($_.Column)/$($_.Rows)/$($_.Block)" }) | Should -Be @('Decision/False/1', 'rows/True/0')
        @($plan.Condition[1].Surrounds) | Should -Be @(1)
        $plan.Directive.Count | Should -Be 7
    }

    It 'says <Case>' -ForEach @(
        @{ Case = 'that a condition has no end'; Lines = '{{#each row}}', '{{#if Subject}}', '{{/each}}'; Message = "A condition begins and never ends: '{{#if Subject}}'*" }
        @{ Case = 'that a condition has no beginning'; Lines = '{{#each row}}', '{{/if}}', '{{/each}}'; Message = "'{{/if}}' belongs to a condition that never began." }
        @{ Case = 'that an else has no condition'; Lines = '{{#each row}}', '{{#else}}', '{{/each}}'; Message = "'{{#else}}' belongs to a condition that never began." }
        @{ Case = 'that a condition has two elses'; Lines = '{{#each row}}', '{{#if Subject}}', '{{#else}}', '{{#else}}', '{{/if}}', '{{/each}}'; Message = "The condition '{{#if Subject}}' has two else markers." }
        @{ Case = 'that a condition on a column stands outside a block'; Lines = '{{#if Subject}}', 'x', '{{/if}}'; Message = "'{{#if Subject}}' names a column but stands outside a block*" }
        @{ Case = 'that a marker has to stand in a line of its own'; Lines = '{{#each row}}', 'x {{#if Subject}}', '{{Subject}}', '{{/if}}', '{{/each}}'; Message = "'{{#if Subject}}' has to stand in a line of its own*" }
        @{ Case = 'that a condition on rows cannot stand in a block'; Lines = '{{#each row}}', '{{#if rows}}', '{{Subject}}', '{{/if}}', '{{/each}}'; Message = "'{{#if rows}}' asks whether a block has rows, so it cannot stand inside a block." }
        @{ Case = 'that a condition on rows has no block'; Lines = '{{#if rows}}', 'x', '{{/if}}'; Message = "'{{#if rows}}' asks whether a block has rows, but no block stands*" }
        @{ Case = 'that a condition reaches out of its block'; Lines = '{{#each row}}', '{{#if Subject}}', '{{/each}}', '{{/if}}'; Message = "'{{#if Subject}}' names a column but stands outside a block*" }
    ) {
        $plan = Get-TestPlan -Body @($Lines | ForEach-Object { Get-TestParagraph $_ })

        @($plan.Problem) -join "`n" | Should -BeLike ($Message -replace '\{', '`{' -replace '\}', '`}')
    }

    It 'says <Case>' -ForEach @(
        @{ Case = 'that a marker is unknown'; Lines = '{{#for row}}', '{{/each}}'; Message = "'{{#for row}}' is neither*" }
        @{ Case = 'that an option of a block is unknown'; Lines = '{{#each row; upside down}}', '{{/each}}'; Message = "*neither*" }
        @{ Case = 'that a placeholder is not complete'; Lines = '{{#each row}}', '{{Subject}', '{{/each}}'; Message = "*not written completely: '{{Subject}'*" }
        @{ Case = 'that a block has no end'; Lines = '{{#each row}}', '{{Subject}}'; Message = '*end marker is missing*' }
        @{ Case = 'that a block has no beginning'; Lines = '{{Subject}}', '{{/each}}'; Message = '*never began*' }
        @{ Case = 'that a block holds a block'; Lines = '{{#each row}}', '{{#each row}}', '{{/each}}'; Message = '*inside a block*' }
    ) {
        $plan = Get-TestPlan -Body @($Lines | ForEach-Object { Get-TestParagraph $_ })

        @($plan.Problem)[0] | Should -BeLike ($Message -replace '\{', '`{' -replace '\}', '`}')
    }

    It 'says that markers in and outside a table do not belong together' {
        $plan = Get-TestPlan -Body (Get-TestParagraph '{{#each row}}'), (Get-TestTable -Row @(, @('{{/each}}')))

        $plan.Problem | Should -BeLike '*do not belong together*'
    }

    It 'says that a block cannot be in a header' {
        $plan = Get-TestPlan -Body (Get-TestParagraph 'x') -Header '{{#each row}}'

        @($plan.Problem)[0] | Should -BeLike '*only be in the text of the document*'
    }

    It 'says that two blocks share a table row' {
        $plan = Get-TestPlan -Body (Get-TestTable -Row @(, @('{{#each row}}a', 'b{{/each}}{{#each row}}c{{/each}}')))

        $plan.Problem | Should -BeLike '*share a line or a table row*'
    }
}

Describe 'The column a name means' {

    BeforeAll {
        $script:Column = @(
            [pscustomobject]@{ Name = 'Title'; Heading = 'Subject'; InView = $true }
            [pscustomobject]@{ Name = 'field_2'; Heading = "Item no$([char]0x2026)"; InView = $true }
            [pscustomobject]@{ Name = 'field_3'; Heading = 'Sub-Item'; InView = $true }
            [pscustomobject]@{ Name = 'Other'; Heading = 'Other'; InView = $false }
            [pscustomobject]@{ Name = 'Same1'; Heading = 'Twice'; InView = $false }
            [pscustomobject]@{ Name = 'Same2'; Heading = 'Twice'; InView = $false }
        )
    }

    It 'takes <Typed> for <Expected>' -ForEach @(
        @{ Typed = 'subject'; Expected = 'Title' }
        @{ Typed = 'Title'; Expected = 'Title' }
        @{ Typed = ' Item  no... '; Expected = 'field_2' }
        @{ Typed = "Sub$([char]0x2011)Item"; Expected = 'field_3' }
        @{ Typed = 'other'; Expected = 'Other' }
    ) {
        InModuleScope Office365Tools -Parameters @{ Typed = $Typed; Expected = $Expected; Column = $script:Column } {
            param($Typed, $Expected, $Column)
            (Find-SpoPlaceholderColumn -Name $Typed -Column $Column).Name | Should -Be $Expected
        }
    }

    It 'takes a format after a colon, and says which names it cannot take' {
        InModuleScope Office365Tools -Parameters @{ Column = $script:Column } {
            param($Column)
            $plan = [pscustomobject]@{
                Value = @('Subject:HH:mm', 'Nobody', 'Twice' | ForEach-Object { [pscustomobject]@{ Body = $_ } })
                Block = @(); Without = @(); Condition = @()
            }

            $resolved = Resolve-SpoWordPlan -Plan $plan -Column $Column

            $resolved.Value['Subject:HH:mm'].Column | Should -Be 'Title'
            $resolved.Value['Subject:HH:mm'].Format | Should -Be 'HH:mm'
            $resolved.Problem[0] | Should -Be "The list has no column for: Nobody. The columns of the view are: Subject, Item no$([char]0x2026), Sub-Item."
            $resolved.Problem[1] | Should -BeLike 'Several columns are called: Twice.*'
        }
    }

    It 'takes the column of a comparison, also where its name has "is" in it' {
        $plan = Get-TestPlan -Body (
            (Get-TestParagraph '{{#each row}}'),
            (Get-TestParagraph '{{#if Subject is not n/a}}'), (Get-TestParagraph 'a'), (Get-TestParagraph '{{/if}}'),
            (Get-TestParagraph '{{#if What is next}}'), (Get-TestParagraph 'b'), (Get-TestParagraph '{{/if}}'),
            (Get-TestParagraph '{{#if What is next is yes}}'), (Get-TestParagraph 'c'), (Get-TestParagraph '{{/if}}'),
            (Get-TestParagraph '{{/each}}'))
        $column = @($script:Column) + [pscustomobject]@{ Name = 'Next'; Heading = 'What is next'; InView = $true }

        InModuleScope Office365Tools -Parameters @{ Plan = $plan; Column = $column } {
            param($Plan, $Column)
            $resolved = Resolve-SpoWordPlan -Plan $Plan -Column $Column

            $resolved.Problem | Should -BeNullOrEmpty
            @(1, 2, 3 | ForEach-Object { "$($resolved.Condition[$_].Column)/$($resolved.Condition[$_].Operator)/$($resolved.Condition[$_].Expected)" }) |
                Should -Be @('Title/IsNot/n/a', 'Next//', 'Next/Is/yes')
        }
    }

    It 'says which column a comparison names that the list has not' {
        $plan = Get-TestPlan -Body (
            (Get-TestParagraph '{{#each row}}'), (Get-TestParagraph '{{#if Nobody is open}}'), (Get-TestParagraph 'a'),
            (Get-TestParagraph '{{/if}}'), (Get-TestParagraph '{{/each}}'))

        InModuleScope Office365Tools -Parameters @{ Plan = $plan; Column = $script:Column } {
            param($Plan, $Column)

            (Resolve-SpoWordPlan -Plan $Plan -Column $Column).Problem | Should -BeLike 'The list has no column for: Nobody.*'
        }
    }

    It 'only says that a column left out is not in the view, and takes the others' {
        $plan = Get-TestPlan -Body (
            (Get-TestParagraph '{{#without Subject, Other, Nobody, Twice}}'),
            (Get-TestParagraph '{{#each row}}'), (Get-TestParagraph 'a'), (Get-TestParagraph '{{/each}}'))

        InModuleScope Office365Tools -Parameters @{ Plan = $plan; Column = $script:Column } {
            param($Plan, $Column)
            $resolved = Resolve-SpoWordPlan -Plan $Plan -Column $Column

            $resolved.Problem | Should -BeNullOrEmpty
            $resolved.Without | Should -Be @('Title')
            $resolved.Absent | Should -Be @('Other', 'Nobody', 'Twice')
        }
    }

    It 'takes the columns of a filter and of a condition too' {
        $plan = Get-TestPlan -Body (
            (Get-TestParagraph '{{#each row; only where Subject, Nobody}}'), (Get-TestParagraph '{{#if Item no...}}'),
            (Get-TestParagraph 'x'), (Get-TestParagraph '{{/if}}'), (Get-TestParagraph '{{/each}}'))

        InModuleScope Office365Tools -Parameters @{ Plan = $plan; Column = $script:Column } {
            param($Plan, $Column)
            $resolved = Resolve-SpoWordPlan -Plan $Plan -Column $Column

            @($resolved.Where[1]) | Should -Be @('Title')
            $resolved.Condition[1].Column | Should -Be 'field_2'
            $resolved.Problem[0] | Should -BeLike 'The list has no column for: Nobody.*'
            @(Get-SpoWordNamedColumn -Resolved $resolved) | Should -Be @('Title', 'field_2')
        }
    }
}

Describe 'The numbers Word draws in front of paragraphs' {

    It 'counts them as Word does' {
        $file = New-TestWordFile -Path (Join-Path $script:Folder 'numbers.dotx') -Body (
            (Get-TestParagraph 'a' 'Head1'), (Get-TestParagraph 'b' 'Head2'), (Get-TestParagraph 'c' 'Head2'), (Get-TestParagraph 'd' 'Head1'),
            (Get-TestParagraph 'e' 'Marked'), (Get-TestParagraph 'f' 'Note'))

        InModuleScope Office365Tools -Parameters @{ File = $file } {
            param($File)
            $document = Read-SpoWordDocument -Path $File
            $body = $document.Part['word/document.xml']
            $labels = Get-SpoWordListLabel -Document $body -Numbering $document.Part['word/numbering.xml'] -Style $document.Style

            @($body.SelectNodes('//w:body/w:p', $document.Namespace) | ForEach-Object { "$($labels[$_])" }) |
                Should -Be @('1.', '1.1', '1.2', '2.', '>', '')
        }
    }

    It 'writes counters as letters and Roman numbers where a list does' -ForEach @(
        @{ Number = 3; Format = 'lowerLetter'; Text = 'c' }
        @{ Number = 28; Format = 'upperLetter'; Text = 'BB' }
        @{ Number = 14; Format = 'lowerRoman'; Text = 'xiv' }
        @{ Number = 1999; Format = 'upperRoman'; Text = 'MCMXCIX' }
        @{ Number = 7; Format = 'decimalZero'; Text = '07' }
        @{ Number = 7; Format = 'decimal'; Text = '7' }
    ) {
        InModuleScope Office365Tools -Parameters @{ Number = $Number; Format = $Format; Text = $Text } {
            param($Number, $Format, $Text)
            ConvertTo-SpoWordNumberText -Number $Number -Format $Format | Should -BeExactly $Text
        }
    }
}

Describe 'Save-SpoTemplate' {

    BeforeEach {
        $global:Fetched = $null
        Mock -ModuleName Office365Tools Assert-SpoConnection { $true }
        Mock -ModuleName Office365Tools Write-O365Log {}
        Mock -ModuleName Office365Tools Get-PnPFile { $global:Fetched = $Url }
        Mock -ModuleName Office365Tools Connect-PnPOnline { 'another connection' }
        Mock -ModuleName Office365Tools Invoke-PnPSPRestMethod { [pscustomobject]@{ ServerRelativeUrl = '/sites/team/Docs/By Id.dotx'; Name = 'By Id.dotx' } }
        InModuleScope Office365Tools { $script:O365State.SiteUrl = 'https://contoso.sharepoint.com/sites/team' }
    }

    AfterAll {
        InModuleScope Office365Tools { $script:O365State.SiteUrl = $null }
        Remove-Variable -Name Fetched -Scope Global -ErrorAction SilentlyContinue
    }

    It 'takes <Form>' -ForEach @(
        @{ Form = 'the address of the file'; Address = 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/Templates/Our%20Letter.dotx?web=1'; Expected = '/sites/team/Shared Documents/Templates/Our Letter.dotx' }
        @{ Form = 'the address of a library view showing it'; Address = 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2Fteam%2FShared%20Documents%2FLetter%2Edotx&parent=x'; Expected = '/sites/team/Shared Documents/Letter.dotx' }
        @{ Form = 'the address of the browser tab it is open in'; Address = 'https://contoso.sharepoint.com/sites/team/_layouts/15/Doc.aspx?sourcedoc=%7B11111111-2222-3333-4444-555555555555%7D&file=By%20Id.dotx&action=default'; Expected = '/sites/team/Docs/By Id.dotx' }
    ) {
        $saved = Save-SpoTemplate -Address $Address -Destination (Join-Path $script:Folder 'saved')

        $global:Fetched | Should -Be $Expected
        Split-Path -Leaf $saved | Should -Be ($Expected -split '/')[-1]
        Should -Invoke -ModuleName Office365Tools Connect-PnPOnline -Times 0 -Exactly
    }

    It 'signs in to another site for a template that is on one' {
        $null = Save-SpoTemplate -Address 'https://contoso.sharepoint.com/sites/forms/Docs/P.dotx' -Destination (Join-Path $script:Folder 'saved')

        Should -Invoke -ModuleName Office365Tools Connect-PnPOnline -Times 1 -Exactly -ParameterFilter { $Url -eq 'https://contoso.sharepoint.com/sites/forms' }
    }

    It 'refuses <Form>, saying why' -ForEach @(
        @{ Form = 'a sharing link'; Address = 'https://contoso.sharepoint.com/:w:/s/team/EAbc123?e=x'; Message = '*sharing link*' }
        @{ Form = 'a file that is no template'; Address = 'https://contoso.sharepoint.com/sites/team/Docs/List.xlsx'; Message = '*not the address of a Word template*' }
        @{ Form = 'something that is no address'; Address = 'Letter'; Message = '*not the address of a Word template*' }
    ) {
        { Save-SpoTemplate -Address $Address -Destination (Join-Path $script:Folder 'saved') } | Should -Throw -ExpectedMessage $Message
        Should -Invoke -ModuleName Office365Tools Get-PnPFile -Times 0 -Exactly
    }

    It 'copies a template that is on this computer' {
        $saved = Save-SpoTemplate -Address "`"$($script:Template)`"" -Destination (Join-Path $script:Folder 'copied')

        $saved | Should -Exist
        Should -Invoke -ModuleName Office365Tools Get-PnPFile -Times 0 -Exactly
    }
}
