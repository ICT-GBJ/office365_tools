<#
    The sign-in the tool menu keeps from one tool to the next, and removes when
    it is closed. PnP.PowerShell is stood in for; the list of kept sign-ins goes
    into a settings folder of its own, never the real one.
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

    $script:Stubbed = @()
    foreach ($name in 'Connect-PnPOnline', 'Disconnect-PnPOnline', 'Get-PnPWeb', 'Get-PnPConnection') {
        Set-Item -Path "function:global:$name" -Value {
            param($Url, $ClientId, [switch]$Interactive, [switch]$PersistLogin, [switch]$ClearPersistedLogin)
        }
        $script:Stubbed += $name
    }

    $script:Folder = Join-Path ([System.IO.Path]::GetTempPath()) "o365-signin-$([guid]::NewGuid().ToString('N'))"
    New-Item -Path $script:Folder -ItemType Directory -Force | Out-Null
    $script:SavedSettings = $env:O365_SETTINGS_PATH
    $script:SavedSettingsFolder = $env:O365_SETTINGS_FOLDER
    $script:SavedPersist = $env:O365_PERSIST_LOGIN
    $env:O365_SETTINGS_PATH = Join-Path $script:Folder 'settings.json'
    $env:O365_SETTINGS_FOLDER = $script:Folder
    $script:List = Join-Path $script:Folder 'signins.json'
    $script:Site = 'https://contoso.sharepoint.com/sites/team'
    $script:App = '00000000-0000-0000-0000-000000000000'
}

AfterAll {
    foreach ($name in $script:Stubbed) { Remove-Item -Path "function:global:$name" -ErrorAction SilentlyContinue }
    $env:O365_SETTINGS_PATH = $script:SavedSettings
    $env:O365_SETTINGS_FOLDER = $script:SavedSettingsFolder
    $env:O365_PERSIST_LOGIN = $script:SavedPersist
    Remove-Item -LiteralPath $script:Folder -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name SignInCalls, SignInFails -Scope Global -ErrorAction SilentlyContinue
    Remove-Module Office365Tools -Force -ErrorAction SilentlyContinue
}

BeforeAll {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseShouldProcessForStateChangingFunctions', '',
        Justification = 'Empties what the mocks of this test record.')]
    param()

    function Clear-SignInRecord {
        $global:SignInCalls = [System.Collections.Generic.List[string]]::new()
        $global:SignInFails = ''
    }
}

Describe 'Connect-O365, keeping the sign-in' {

    BeforeEach {
        Clear-SignInRecord
        Remove-Item -LiteralPath $script:List -ErrorAction SilentlyContinue
        $env:O365_PERSIST_LOGIN = '1'
        Mock -ModuleName Office365Tools Assert-SpoPnPModule {}
        Mock -ModuleName Office365Tools Write-O365Log {}
        Mock -ModuleName Office365Tools Connect-PnPOnline {
            # Asked for by name: under strict mode a switch that was not passed
            # is not there to read.
            $how = @(
                'connect'
                if (Get-Variable -Name Interactive -ValueOnly -ErrorAction Ignore) { 'interactive' }
                if (Get-Variable -Name PersistLogin -ValueOnly -ErrorAction Ignore) { 'persist' }
            ) -join ' '
            $global:SignInCalls.Add($how)
        }
        Mock -ModuleName Office365Tools Get-PnPWeb { if ($global:SignInFails -eq 'web') { throw 'expired' } }
        Mock -ModuleName Office365Tools Get-PnPConnection { 'connection' }
    }

    AfterAll { $env:O365_PERSIST_LOGIN = $script:SavedPersist }

    It 'signs in with the browser the first time, keeps it, and notes it without any secret' {
        Connect-O365 -SiteUrl $script:Site -ClientId $script:App -Interactive

        $global:SignInCalls | Should -Be @('connect interactive persist')
        $noted = Get-Content -LiteralPath $script:List -Raw | ConvertFrom-Json
        @($noted).Count | Should -Be 1
        @($noted[0].PSObject.Properties.Name) | Should -Be @('SiteUrl', 'ClientId')
    }

    It 'goes on without the browser the next time' {
        Connect-O365 -SiteUrl $script:Site -ClientId $script:App -Interactive
        $global:SignInCalls.Clear()

        Connect-O365 -SiteUrl $script:Site -ClientId $script:App -Interactive

        $global:SignInCalls | Should -Be @('connect')
        @(Get-Content -LiteralPath $script:List -Raw | ConvertFrom-Json).Count | Should -Be 1
    }

    It 'signs in with the browser again when the kept sign-in no longer works' {
        Connect-O365 -SiteUrl $script:Site -ClientId $script:App -Interactive
        $global:SignInCalls.Clear()
        $global:SignInFails = 'web'

        Connect-O365 -SiteUrl $script:Site -ClientId $script:App -Interactive

        $global:SignInCalls | Should -Be @('connect', 'connect interactive persist')
    }

    It 'keeps nothing unless asked to' {
        $env:O365_PERSIST_LOGIN = $null

        Connect-O365 -SiteUrl $script:Site -ClientId $script:App -Interactive

        $global:SignInCalls | Should -Be @('connect interactive')
        Test-Path -LiteralPath $script:List | Should -BeFalse
    }

    It 'keeps it for -PersistLogin as well' {
        $env:O365_PERSIST_LOGIN = $null

        Connect-O365 -SiteUrl $script:Site -ClientId $script:App -PersistLogin

        $global:SignInCalls | Should -Be @('connect persist')
        Test-Path -LiteralPath $script:List | Should -BeTrue
    }
}

Describe 'Remove-O365SavedSignIn' {

    BeforeEach {
        Clear-SignInRecord
        ConvertTo-Json -InputObject @(
            [pscustomobject]@{ SiteUrl = $script:Site; ClientId = $script:App }
            [pscustomobject]@{ SiteUrl = 'https://contoso.sharepoint.com/sites/other'; ClientId = $script:App }
        ) | Set-Content -LiteralPath $script:List -Encoding utf8
        Mock -ModuleName Office365Tools Assert-SpoPnPModule {}
        Mock -ModuleName Office365Tools Write-O365Log {}
        Mock -ModuleName Office365Tools Connect-PnPOnline {
            if ($global:SignInFails -and $Url -like "*$($global:SignInFails)") { throw 'no sign-in' }
            $global:SignInCalls.Add("connect $Url")
        }
        Mock -ModuleName Office365Tools Disconnect-PnPOnline {
            if (Get-Variable -Name ClearPersistedLogin -ValueOnly -ErrorAction Ignore) { $global:SignInCalls.Add('clear') }
        }
    }

    It 'clears each kept sign-in, and then there is no list' {
        Remove-O365SavedSignIn

        @($global:SignInCalls | Where-Object { $_ -eq 'clear' }).Count | Should -Be 2
        Test-Path -LiteralPath $script:List | Should -BeFalse
    }

    It 'keeps in the list what could not be removed, and says so' {
        $global:SignInFails = '/other'

        Remove-O365SavedSignIn

        @((Get-Content -LiteralPath $script:List -Raw | ConvertFrom-Json).SiteUrl) | Should -Be @('https://contoso.sharepoint.com/sites/other')
        Should -Invoke -ModuleName Office365Tools Write-O365Log -ParameterFilter { $Message -like '*could not be removed*no sign-in*' }
    }

    It 'removes nothing under -WhatIf' {
        Remove-O365SavedSignIn -WhatIf

        $global:SignInCalls | Should -BeNullOrEmpty
        @(Get-Content -LiteralPath $script:List -Raw | ConvertFrom-Json).Count | Should -Be 2
    }

    It 'does nothing, and needs no PnP.PowerShell, when nothing is kept' {
        Remove-Item -LiteralPath $script:List

        Remove-O365SavedSignIn

        Should -Invoke -ModuleName Office365Tools Assert-SpoPnPModule -Times 0 -Exactly
    }
}
