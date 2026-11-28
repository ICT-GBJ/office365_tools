<#
.SYNOPSIS
    Removes the sign-ins kept while the tool menu was open.
.DESCRIPTION
    Start-Tool.ps1 runs this in PowerShell 7 when the menu is closed. It can be
    run by hand after a window was closed some other way.
.PARAMETER Language
    en, de or auto, for this run only.
.EXAMPLE
    pwsh packaging/Clear-SignIn.ps1
#>
[CmdletBinding()]
param(
    [Parameter()]
    [string]$Language
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..' 'src' 'Office365Tools' 'Office365Tools.psd1')
if ($Language) { Set-O365Language -Language $Language -SessionOnly -WhatIf:$false }

Remove-O365SavedSignIn -Confirm:$false
