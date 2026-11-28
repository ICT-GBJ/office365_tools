<#
    Where the tools may write: never into a copy of the program, and into a
    SharePoint folder by its address.
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSAvoidGlobalVars', '',
    Justification = 'A mock body runs in Pester''s own scope; what it shares with the test is global and removed afterwards.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    'PSReviewUnusedParameter', '',
    Justification = 'The stand-ins for the PnP commands declare the parameters the mocks are asked about.')]
param()

BeforeAll {
    $script:RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
    Import-Module (Join-Path $script:RepoRoot 'src/Office365Tools/Office365Tools.psd1') -Force
    Set-O365Language -Language en -SessionOnly
    . (Join-Path $script:RepoRoot 'src/Office365Tools/Private/Shared/OutputPath.ps1')

    $script:Folder = Join-Path ([System.IO.Path]::GetTempPath()) "o365-output-$([guid]::NewGuid().ToString('N'))"
    New-Item -Path $script:Folder -ItemType Directory -Force | Out-Null

    $script:Stubbed = @()
    foreach ($name in 'Add-PnPFile', 'Get-PnPFolderItem', 'Connect-PnPOnline') {
        Set-Item -Path "function:global:$name" -Value {
            param($Url, $ClientId, [switch]$Interactive, [switch]$ReturnConnection, $Path, $Folder, $NewFileName,
                $FolderSiteRelativeUrl, $ItemName, $ItemType, $Connection)
        }
        $script:Stubbed += $name
    }
}

AfterAll {
    foreach ($name in $script:Stubbed) { Remove-Item -Path "function:global:$name" -ErrorAction SilentlyContinue }
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

Describe 'A folder inside a copy of the tools' {

    It 'is found in this checkout, also for a folder that is not there yet' {
        Get-O365ToolFolder -Path (Join-Path $script:RepoRoot 'out/not/yet') | Should -Be $script:RepoRoot
    }

    It 'is found in an extracted ZIP of the source, which has no .git' {
        $copy = Join-Path $script:Folder 'office365_tools-0.7 (2)/office365_tools-0.7'
        $module = Join-Path $copy 'src/Office365Tools'
        New-Item -Path $module -ItemType Directory -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $module 'Office365Tools.psd1') -Value '@{}'

        Get-O365ToolFolder -Path (Join-Path $copy 'packaging/Reports') | Should -Be $copy
    }

    It 'is found in any other checkout' {
        $copy = Join-Path $script:Folder 'checkout'
        New-Item -Path (Join-Path $copy '.git') -ItemType Directory -Force | Out-Null

        Get-O365ToolFolder -Path (Join-Path $copy 'a') | Should -Be $copy
    }

    It 'is the launcher''s cache of releases' -Skip:(-not $env:LOCALAPPDATA) {
        $cache = Join-Path $env:LOCALAPPDATA 'office365_tools'

        Get-O365ToolFolder -Path (Join-Path $cache 'reports') | Should -Be $cache
    }

    It 'is not found elsewhere, nor beside a folder whose name merely begins alike' {
        Get-O365ToolFolder -Path (Join-Path $script:Folder 'plain/Reports') | Should -BeNullOrEmpty
        if ($env:LOCALAPPDATA) {
            Get-O365ToolFolder -Path (Join-Path $env:LOCALAPPDATA 'office365_tools_other') | Should -BeNullOrEmpty
        }
    }

    It 'follows the folder PowerShell is in for a relative path' {
        Push-Location -LiteralPath $script:RepoRoot
        try { Get-O365ToolFolder -Path 'out' | Should -Be $script:RepoRoot }
        finally { Pop-Location }
    }

    It 'is not where reports go by default' {
        $saved = $env:O365_REPORT_FOLDER
        try {
            $env:O365_REPORT_FOLDER = $null
            $default = Get-O365ReportFolder

            $default | Should -Match 'Office365-Tools.Reports$'
            Get-O365ToolFolder -Path $default | Should -BeNullOrEmpty
            $env:O365_REPORT_FOLDER = 'X:\elsewhere'
            Get-O365ReportFolder | Should -Be 'X:\elsewhere'
        }
        finally { $env:O365_REPORT_FOLDER = $saved }
    }
}

Describe 'Where the settings go' {

    BeforeEach {
        $script:Saved = $env:O365_SETTINGS_FOLDER
        $env:O365_SETTINGS_FOLDER = $null
    }

    AfterEach {
        $env:O365_SETTINGS_FOLDER = $script:Saved
    }

    It 'is the publisher''s folder for these tools in the local application data' -Skip:(-not $env:LOCALAPPDATA) {
        Get-O365SettingsFolder | Should -Be (Join-Path (Join-Path $env:LOCALAPPDATA 'gbj') 'office365_tools')
    }

    It 'is no copy of the tools, though the launcher''s cache has a similar name' {
        Get-O365ToolFolder -Path (Get-O365SettingsFolder) | Should -BeNullOrEmpty
    }

    It 'can be named by O365_SETTINGS_FOLDER' {
        $env:O365_SETTINGS_FOLDER = Join-Path $script:Folder 'named'

        Get-O365SettingsFolder | Should -Be (Join-Path $script:Folder 'named')
    }
}

Describe 'Add-SpoDocument' {

    BeforeAll {
        $script:File = Join-Path $script:Folder 'Protokoll.pdf'
        [System.IO.File]::WriteAllText($script:File, 'twelve bytes')
        $script:Address = 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/Protokolle'
    }

    BeforeEach {
        $global:Uploaded = $null
        $global:ThereAlready = $false
        $global:ThereLength = 12
        Mock -ModuleName Office365Tools Assert-SpoConnection { $true }
        Mock -ModuleName Office365Tools Write-O365Log {}
        Mock -ModuleName Office365Tools Connect-PnPOnline { 'another connection' }
        Mock -ModuleName Office365Tools Add-PnPFile { $global:Uploaded = @{ Folder = $Folder; Name = $NewFileName } }
        Mock -ModuleName Office365Tools Get-PnPFolderItem {
            if ($global:Uploaded -and $ItemName -eq $global:Uploaded.Name) { return [pscustomobject]@{ Length = $global:ThereLength } }
            if ($global:ThereAlready) { return [pscustomobject]@{ Length = 1 } }
        }
        InModuleScope Office365Tools { $script:O365State.SiteUrl = 'https://contoso.sharepoint.com/sites/team' }
    }

    AfterAll {
        InModuleScope Office365Tools { $script:O365State.SiteUrl = $null }
        Remove-Variable -Name Uploaded, ThereAlready, ThereLength -Scope Global -ErrorAction SilentlyContinue
    }

    It 'uploads into the folder the address names, and says where the file is' {
        $sent = Add-SpoDocument -Path $script:File -FolderUrl $script:Address

        $global:Uploaded.Folder | Should -Be 'Shared Documents/Protokolle'
        $global:Uploaded.Name | Should -Be 'Protokoll.pdf'
        $sent.Url | Should -Be 'https://contoso.sharepoint.com/sites/team/Shared%20Documents/Protokolle/Protokoll.pdf'
        Should -Invoke -ModuleName Office365Tools Connect-PnPOnline -Times 0 -Exactly
    }

    It 'does not replace a file that is there; the new one gets the time added' {
        $global:ThereAlready = $true

        (Add-SpoDocument -Path $script:File -FolderUrl $script:Address).Name | Should -Match '^Protokoll-\d{8}_\d{6}\.pdf$'
    }

    It 'stops when what arrived is not as long as the file' {
        $global:ThereLength = 5

        { Add-SpoDocument -Path $script:File -FolderUrl $script:Address } | Should -Throw -ExpectedMessage '*did not arrive whole*'
    }

    It 'signs in to another site for a folder on one' {
        $null = Add-SpoDocument -Path $script:File -FolderUrl 'https://contoso.sharepoint.com/sites/vorstand/Docs'

        Should -Invoke -ModuleName Office365Tools Connect-PnPOnline -Times 1 -Exactly -ParameterFilter { $Url -eq 'https://contoso.sharepoint.com/sites/vorstand' }
    }

    It 'refuses <Form>, uploading nothing' -ForEach @(
        @{ Form = 'a site without a folder'; Address = 'https://contoso.sharepoint.com/sites/team' }
        @{ Form = 'a list'; Address = 'https://contoso.sharepoint.com/sites/team/Lists/Aufgaben/AllItems.aspx' }
        @{ Form = 'a sharing link'; Address = 'https://contoso.sharepoint.com/:f:/s/team/EAbc?e=x' }
    ) {
        { Add-SpoDocument -Path $script:File -FolderUrl $Address } | Should -Throw
        Should -Invoke -ModuleName Office365Tools Add-PnPFile -Times 0 -Exactly
    }

    It 'uploads nothing under -WhatIf' {
        Add-SpoDocument -Path $script:File -FolderUrl $script:Address -WhatIf

        Should -Invoke -ModuleName Office365Tools Add-PnPFile -Times 0 -Exactly
    }
}
