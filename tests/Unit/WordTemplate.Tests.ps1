<#
    Finding the places of a Word template, and fetching one from SharePoint.

    No tenant and no Word are needed: the template is built by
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
}

AfterAll {
    foreach ($name in $script:Stubbed) { Remove-Item -Path "function:global:$name" -ErrorAction SilentlyContinue }
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

Describe 'Get-SpoTemplatePlace' {

    BeforeAll {
        $script:Place = Get-SpoTemplatePlace -Path $script:Template
        $script:Body = $script:Place.Section | Where-Object Name -EQ 'Body'
    }

    It 'finds each content control once, by its title, but no container or table of contents' {
        $script:Place.Field.Name | Should -Be @('Readers', 'Day', 'Place', 'Room', 'Inner')
    }

    It 'says what a field holds, how often it stands in the template, and what kind it is' {
        $field = @{}
        foreach ($entry in $script:Place.Field) { $field[$entry.Name] = $entry }

        $field.Readers.Text | Should -Be "- Name`n- Name"
        $field.Readers.MultiLine | Should -BeTrue
        $field.Day.Kind | Should -Be 'Date'
        $field.Day.MultiLine | Should -BeFalse
        # Once in the body and once in the header.
        $field.Place.Count | Should -Be 2
        $field.Place.Text | Should -Be 'Town'
    }

    It 'finds the bookmarks of the body in their order, and no hidden one' {
        $script:Place.Section.Name | Should -Be @('Overview', 'Body', 'Rows', 'Annex')
    }

    It 'gives every line of a section its style, text and parts' {
        $script:Body.Line.Count | Should -Be 14
        $script:Body.Line[0].Style | Should -Be 'heading 1'
        $script:Body.Line[2].Part | Should -Be @('ref', 'OWNER')
        $script:Body.Line[4].Text | Should -Be "+`tdone`t00/00`tTASK"
    }

    It 'gives headings their level and numbered lines their list level' {
        @($script:Body.Line | Where-Object Level -EQ 2).Index | Should -Be @(10)
        @($script:Body.Line | Where-Object Level -EQ 1).Index | Should -Be @(1, 4, 6, 13)
        $script:Body.Line[7].Level | Should -BeNullOrEmpty
        $script:Body.Line[7].ListLevel | Should -Be 1

        $overview = $script:Place.Section | Where-Object Name -EQ 'Overview'
        $overview.Line.ListLevel | Should -Be @(1, 1, 2, 1)
        @($overview.Line | Where-Object { $null -ne $_.Level }) | Should -BeNullOrEmpty
    }

    It 'names each numbered line with the number Word shows in front of it' {
        $script:Body.Line[0].Label | Should -Be '1.'
        # The fixed heading, then the item and its sub-item, then the last one.
        @($script:Body.Line | Where-Object { $null -ne $_.Level } | ForEach-Object { $_.Label }) |
            Should -Be @('1.', '2.', '3.', '3.1', '4.')
        $script:Body.Line[7].Label | Should -Be '>'
        $script:Body.Line[1].Label | Should -BeNullOrEmpty

        $overview = $script:Place.Section | Where-Object Name -EQ 'Overview'
        $overview.Line.Label | Should -Be @('1.', '2.', '2.1', '3.')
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

    It 'does not count the paragraph a bookmark merely ends at' {
        $script:Body.Line[-1].Text | Should -Be 'none'
    }

    It 'takes the rows of a table for a bookmark that runs across cells' {
        $rows = $script:Place.Section | Where-Object Name -EQ 'Rows'

        $rows.Line.Count | Should -Be 1
        $rows.Line[0].Kind | Should -Be 'Row'
        $rows.Line[0].Part | Should -Be @('0', 'SUBJECT', 'OWNER')
    }

    It 'takes a bookmark around one paragraph as a section of one line' {
        $annex = $script:Place.Section | Where-Object Name -EQ 'Annex'

        $annex.Line.Count | Should -Be 1
        $annex.Line[0].Kind | Should -Be 'Paragraph'
    }

    It 'tells a changed section from the one before by its fingerprint' {
        $changed = New-TestWordTemplate -Path (Join-Path $script:Folder 'changed.dotx') -Closing 'nothing'
        $after = Get-SpoTemplatePlace -Path $changed

        ($after.Section | Where-Object Name -EQ 'Body').Fingerprint | Should -Not -Be $script:Body.Fingerprint
        ($after.Section | Where-Object Name -EQ 'Overview').Fingerprint |
            Should -Be ($script:Place.Section | Where-Object Name -EQ 'Overview').Fingerprint
    }

    It 'refuses <Name>' -ForEach @(
        @{ Name = 'note.txt' }
        @{ Name = 'broken.dotx' }
    ) {
        $file = Join-Path $script:Folder $Name
        Set-Content -LiteralPath $file -Value 'x'

        { Get-SpoTemplatePlace -Path $file } | Should -Throw -ExpectedMessage '*not a Word template*'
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
