<#
    Saying what goes into which place of a Word template: the proposal, the
    check against the template and the list, and the file it is kept in.

    No tenant and no Word are needed: the template is built by
    WordTemplate.Stubs.ps1 and the list is stood in for.
#>

BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../../src/Office365Tools/Office365Tools.psd1') -Force
    Set-O365Language -Language en -SessionOnly
    . (Join-Path $PSScriptRoot 'WordTemplate.Stubs.ps1')

    $script:Folder = Join-Path ([System.IO.Path]::GetTempPath()) "o365-mapping-test-$([guid]::NewGuid().ToString('N'))"
    New-Item -Path $script:Folder -ItemType Directory -Force | Out-Null
    $script:Place = Get-SpoTemplatePlace -Path (New-TestWordTemplate -Path (Join-Path $script:Folder 'Letter.dotx'))

    $column = { param($Name, $Heading) [pscustomobject]@{ Name = $Name; Heading = $Heading; RichText = $false } }
    $script:Column = @(
        & $column 'Nr0' 'Item no.'
        & $column 'Title' 'Subject'
        & $column 'Owner' 'Responsible'
        & $column 'Day_x0020_1' 'day'
        & $column 'Room' 'Where'
    )

    $script:Body = $script:Place.Section | Where-Object Name -EQ 'Body'
    # A mapping that uses most of what there is.
    function Get-TestMapping {
        @{
            FileName   = '{template} {Day}'
            DateFormat = 'dd.MM.yyyy'
            LeftOut    = @('Hidden', 'Other')
            ListAtEnd  = $true
            Field      = @(
                @{ Name = 'Readers'; Source = 'Ask' }
                @{ Name = 'Day'; Source = 'Column'; Column = 'Day_x0020_1'; Confirm = $true }
                @{ Name = 'Place'; Source = 'Today' }
                @{ Name = 'Room'; Source = 'Keep' }
                @{ Name = 'Inner'; Source = 'Keep' }
            )
            Section    = @(
                @{
                    Name        = 'Body'
                    Fingerprint = $script:Body.Fingerprint
                    Ask         = @(2)
                    Block       = @(
                        @{
                            First = 6; Last = 12; Source = 'Rows'; SortBy = @('Nr0', 'Title'); LevelBy = 'Nr0'
                            Level = @(@{ Number = 1; Line = 6 }, @{ Number = 2; Line = 10 })
                            Line  = @(
                                @{ Index = 6; Part = @(@{ Index = 1; Source = 'Column'; Column = 'Title' }) }
                                @{ Index = 9; Part = @(@{ Index = 1; Source = 'Empty' }, @{ Index = 2; Source = 'Column'; Column = 'Owner' }) }
                                @{ Index = 11; AsIs = $true }
                            )
                        }
                        @{ First = 5; Last = 5; Source = 'Typed'; Line = @(@{ Index = 5; Part = @(@{ Index = 3; Source = 'Ask' }) }) }
                    )
                }
            )
        }
    }
}

AfterAll {
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

Describe 'Get-SpoViewColumn' {

    It 'gives the columns of the view with their headings and which hold rich text' {
        Mock -ModuleName Office365Tools Resolve-SpoListSelection {
            [pscustomobject]@{ Column = @('Title', 'Notes', 'Odd'); Header = @{ Title = 'Subject'; Notes = 'Notes' }; RichText = @('Notes') }
        }

        $columns = @(Get-SpoViewColumn -Library Duties -View Now)

        $columns.Name | Should -Be @('Title', 'Notes', 'Odd')
        $columns.Heading | Should -Be @('Subject', 'Notes', 'Odd')
        $columns.RichText | Should -Be @($false, $true, $false)
        Should -Invoke -ModuleName Office365Tools Resolve-SpoListSelection -ParameterFilter { $Library -eq 'Duties' -and $View -eq 'Now' }
    }
}

Describe 'Get-SpoTemplateSuggestion' {

    It 'gives a field named like a column that column, and asks for the others' {
        $mapping = Get-SpoTemplateSuggestion -Place $script:Place -Column $script:Column
        $field = @{}
        foreach ($entry in $mapping.Field) { $field[$entry.Name] = $entry }

        # By heading, whatever the case; and by internal name.
        $field.Day.Source | Should -Be 'Column'
        $field.Day.Column | Should -Be 'Day_x0020_1'
        $field.Room.Column | Should -Be 'Room'
        $field.Readers.Source | Should -Be 'Ask'
        @($mapping.Section) | Should -BeNullOrEmpty
        $mapping.FileName | Should -Be '{template} {today:yyyy-MM-dd}'
    }
}

Describe 'A mapping kept in a file' {

    It 'is read back as it was written' {
        $path = Join-Path $script:Folder 'deep/er/letter.xml'
        Export-SpoTemplateMapping -Mapping (Get-TestMapping) -Path $path | Should -Be $path

        $read = Read-SpoTemplateMapping -Path $path
        $written = InModuleScope Office365Tools -Parameters @{ Mapping = (Get-TestMapping) } { param($Mapping) ConvertTo-SpoTemplateMapping -InputObject $Mapping }

        ($read | ConvertTo-Json -Depth 8) | Should -Be ($written | ConvertTo-Json -Depth 8)
    }

    It 'holds names and choices, and nothing under -WhatIf' {
        $path = Join-Path $script:Folder 'whatif.xml'

        Export-SpoTemplateMapping -Mapping (Get-TestMapping) -Path $path -WhatIf | Should -BeNullOrEmpty

        Test-Path -LiteralPath $path | Should -BeFalse
    }

    It 'refuses <What>' -ForEach @(
        @{ What = 'another XML file'; Content = '<Other/>' }
        @{ What = 'a file that is no XML'; Content = 'x' }
        @{ What = 'a choice that does not exist'; Content = '<TemplateMapping version="1"><Field name="Day" source="Guess"/></TemplateMapping>' }
    ) {
        $path = Join-Path $script:Folder 'bad.xml'
        Set-Content -LiteralPath $path -Value $Content

        { Read-SpoTemplateMapping -Path $path } | Should -Throw -ExpectedMessage '*bad.xml*'
    }
}

Describe 'Test-SpoTemplateMapping' {

    It 'finds nothing in a mapping that fits' {
        @(Test-SpoTemplateMapping -Mapping (Get-TestMapping) -Place $script:Place -Column $script:Column) | Should -BeNullOrEmpty
    }

    It 'reports a column that is gone, for the field and for the section that use it' {
        $columns = @($script:Column | Where-Object Name -NotIn 'Day_x0020_1', 'Owner')

        $found = @(Test-SpoTemplateMapping -Mapping (Get-TestMapping) -Place $script:Place -Column $columns)

        @($found | ForEach-Object { "$($_.Severity) $($_.Kind) $($_.Name)" }) | Should -Be @('Error Field Day', 'Error Section Body')
        $found[1].Message | Should -BeLike "*'Owner'*'Body'*"
    }

    It 'reports a field that is gone, and notes a new one' {
        $mapping = Get-TestMapping
        $mapping.Field = @($mapping.Field | Where-Object { $_.Name -ne 'Room' }) + @{ Name = 'Gone'; Source = 'Ask' }

        $found = @(Test-SpoTemplateMapping -Mapping $mapping -Place $script:Place -Column $script:Column)

        @($found | ForEach-Object { "$($_.Severity) $($_.Name)" }) | Should -Be @('Error Gone', 'Info Room')
    }

    It 'reports <What>' -ForEach @(
        @{ What = 'a changed section'; Change = { param($m) $m.Section[0].Fingerprint = '000000000000' }; Message = '*changed*' }
        @{ What = 'a section that is gone'; Change = { param($m) $m.Section[0].Name = 'Other' }; Message = "*no section 'Other'*" }
        @{ What = 'lines that do not exist'; Change = { param($m) $m.Section[0].Block[0].Last = 99 }; Message = '*lines*' }
        @{ What = 'two blocks on one line'; Change = { param($m) $m.Section[0].Block[1].Last = 6 }; Message = '*lines*' }
        @{ What = 'a line both repeated and asked for'; Change = { param($m) $m.Section[0].Ask = @(7) }; Message = '*lines*' }
        @{ What = 'a typed answer in a block of rows'; Change = { param($m) $m.Section[0].Block[0].Line[0].Part[0].Source = 'Ask' }; Message = '*lines*' }
    ) {
        $mapping = Get-TestMapping
        & $Change $mapping

        $found = @(Test-SpoTemplateMapping -Mapping $mapping -Place $script:Place -Column $script:Column)

        @($found | Where-Object Severity -EQ 'Error').Count | Should -BeGreaterThan 0
        @($found.Message) -like $Message | Should -Not -BeNullOrEmpty
    }
}
