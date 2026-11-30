<#
.SYNOPSIS
    The repository's half of the double-click launcher: finds the tools, asks
    which one, and hands over to it.
.DESCRIPTION
    After a tool has run, it asks what next: the same tool again, another one,
    the menu, or close. The window closes only on close. A sign-in is kept from
    one tool to the next while it is open, and removed when it is closed.

    packaging/Office365-Tools.cmd is handed out, and a copy on someone's
    machine never changes. So it does as little as it can: it fetches the
    newest release of this repository -- the newest tag named vX.Y -- and
    hands over to this script in it. Whatever happens after that -- the menu,
    the settings file, how a tool is started -- can change with a release and
    reaches everyone who already has a launcher.

    The launcher never runs the code of a checkout. To try a change before it
    is tagged, start this script from the checkout, with no parameters.

    The parameters below are what every launcher handed out passes. They are
    the contract: a launcher from before a parameter was added does not pass
    it, so a new one needs a default that does what that launcher expects, and
    none of them can be renamed or removed. tests/Unit/Launcher.Tests.ps1
    checks that what the launcher passes is accepted here.

    Runs under Windows PowerShell 5.1 -- no ternaries, no ??, no -Parallel --
    and stays plain ASCII.
.PARAMETER Root
    The release the launcher fetched. Defaults to the repository this script
    is in.
.PARAMETER LauncherPath
    The launcher itself. The settings files are kept in the person's own folder,
    %LOCALAPPDATA%\gbj\office365_tools; one found beside the launcher
    is moved there. Defaults to the launcher beside this script.
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File packaging\Start-Tool.ps1

    Runs the tools of this checkout, as the launcher would run a release.
.PARAMETER Tool
    The tool a launcher is pinned to, the name of its folder under packaging\.
    Empty: every tool there.
.PARAMETER Dropped
    A folder dragged onto the launcher, if there was one. Only the first tool run
    gets it.
#>
[CmdletBinding()]
param(
    [string]$Root = '',

    [string]$LauncherPath = '',

    [string]$Tool = '',

    [string]$Dropped = ''
)

$ErrorActionPreference = 'Stop'

# Started by hand from a checkout: the repository this script is in, and the
# launcher beside it. Here rather than as parameter defaults, where Windows
# PowerShell does not know $PSScriptRoot yet.
if (-not $Root) { $Root = Split-Path -Parent $PSScriptRoot }
if (-not $LauncherPath) { $LauncherPath = Join-Path $PSScriptRoot 'Office365-Tools.cmd' }

# Every folder in here with a tool.psd1 in it is a tool.
$ToolFolder = 'packaging'

$SETUP_PROBLEM = 2

$here = Split-Path -Parent $LauncherPath

function Write-Problem {
    param(
        [string]$Title,
        [string[]]$Detail
    )

    Write-Host ''
    Write-Host "  $Title" -ForegroundColor Red
    Write-Host ''
    foreach ($line in $Detail) {
        Write-Host "  $line" -ForegroundColor Gray
    }
    Write-Host ''
}

# -- Language ----------------------------------------------------------------
# One language per run, chosen the same way for every tool: the environment,
# the language saved for the user, the Windows display language. The lookup is
# the very file the module and the tools use, so none of them can drift.
$languageFile = Join-Path $Root 'src\Office365Tools\Private\Shared\Language.ps1'
$outputFile = Join-Path $Root 'src\Office365Tools\Private\Shared\OutputPath.ps1'
$inputFile = Join-Path $Root 'src\Office365Tools\Private\Shared\ConsoleInput.ps1'

# Nothing can be said in a language until this file is there, so this one
# message is English only.
foreach ($needed in $languageFile, $outputFile, $inputFile) {
    if (-not (Test-Path -LiteralPath $needed)) {
        Write-Problem -Title 'Part of the tools is missing.' -Detail @(
            "Not found: $($needed.Substring($Root.Length).TrimStart('\'))",
            '',
            'Show this window to whoever sent you this file.')
        exit $SETUP_PROBLEM
    }
}

. $languageFile
# Where the tools write unless told otherwise, the same rule the tools follow.
. $outputFile
# What a pasted text leaves in the console after an answer that is none.
. $inputFile

$menuResources = @(
    (Join-Path $Root 'src\Office365Tools\Resources'),
    (Join-Path (Join-Path $Root $ToolFolder) 'Resources'))

# Set when the menu changes the language: the tool is then told, so the rest of
# the run is in it whatever else is set, saved or not. A choice made just now
# beats the saved one, an environment variable and a language in the tool's own
# settings file; when nothing was chosen here, none of them is overridden.
$script:ExplicitLanguage = ''

function Select-MenuLanguage {
    param(
        [string]$Requested
    )

    $script:LanguageInUse = Resolve-O365Language -Language $Requested
    $script:Strings = Import-O365StringTable -Language $script:LanguageInUse.Language -Path $menuResources
}

function Get-MenuString {
    param(
        [Parameter(Mandatory, Position = 0)]
        [string]$Key,

        [Parameter(Position = 1, ValueFromRemainingArguments)]
        [object[]]$FormatArguments = @()
    )

    return (Format-O365String -Table $script:Strings -Key $Key -FormatArguments $FormatArguments)
}

# The user guide on GitHub Pages, in the given language: the German pages are
# under de/, every other language gets the English ones.
function Get-DocumentationUrl {
    param(
        [string]$Language
    )

    $site = 'https://gbj-ict.github.io/office365_tools/'
    if ($Language -eq 'de') { return $site + 'de/' }

    return $site
}

# A text of several lines, for Write-Problem: one line per line of the text.
function Get-MenuLines {
    param(
        [Parameter(Mandatory, Position = 0)]
        [string]$Key,

        [Parameter(Position = 1, ValueFromRemainingArguments)]
        [object[]]$FormatArguments = @()
    )

    $text = Format-O365String -Table $script:Strings -Key $Key -FormatArguments $FormatArguments

    return @($text -split "`r?`n")
}

Select-MenuLanguage -Requested ''

# German umlauts need a console that decodes UTF-8. The .cmd launcher already
# switched the code page; this covers a start from anywhere else.
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { Write-Verbose $_ }

# What a tool shows of itself -- its title and its description -- in the
# language in use: the tool's own words from its Resources folder, and what
# tool.psd1 says where it has none. One entry per tool, in the same order. The
# tool.psd1 data itself stays as it was read; it is what the menu's choice is an
# index into.
function Get-ToolDisplay {
    param(
        [object[]]$Tools
    )

    foreach ($entry in $Tools) {
        $table = Import-O365StringTable -Language $script:LanguageInUse.Language -Path (Join-Path $entry.Folder 'Resources')

        $title = [string]$entry['Title']
        $description = [string]$entry['Description']

        if ($table.ContainsKey("Tool.$($entry.Name).Title")) { $title = [string]$table["Tool.$($entry.Name).Title"] }
        if ($table.ContainsKey("Tool.$($entry.Name).Description")) { $description = [string]$table["Tool.$($entry.Name).Description"] }

        @{ Name = $entry.Name; Title = $title; Description = $description }
    }
}

# What happens once a language has been chosen in the menu: the rest of the run
# is in it, the tool is told, and if it could not be remembered, a line says so.
function Use-MenuLanguageChoice {
    param(
        [string]$Choice,
        [bool]$Saved
    )

    Select-MenuLanguage -Requested $Choice
    $script:ExplicitLanguage = $script:LanguageInUse.Language

    if (-not $Saved) {
        Write-Host ('  ' + (Get-MenuString 'Language.NotSaved' (Get-O365SettingsPath))) -ForegroundColor Yellow
    }
}

# A tool.psd1 is read as data -- the way Import-PowerShellDataFile reads one,
# which a Windows PowerShell started from PowerShell 7 can fail to find. Plain
# values only; anything that would have to run to produce a value is refused.
function Read-Tool {
    param(
        [string]$Folder
    )

    $name = Split-Path -Leaf $Folder
    $path = Join-Path $Folder 'tool.psd1'
    $shown = "$ToolFolder\$name\tool.psd1"

    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$parseErrors)
    if ($parseErrors) {
        throw "$shown does not parse: $($parseErrors[0].Message)"
    }

    $table = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.HashtableAst] }, $false)
    if (-not $table) {
        throw "$shown describes no tool"
    }

    $entry = $table.SafeGetValue()
    foreach ($field in 'Title', 'Entry', 'Settings') {
        if (-not $entry[$field]) {
            throw "$shown has no $field"
        }
    }

    $entry.Name = $name
    $entry.Folder = $Folder
    return $entry
}

# A launcher pinned to one tool reads that tool's folder and no other, so a
# mistake in another tool's tool.psd1 cannot stop it.
function Get-ToolSet {
    param(
        [string]$Pinned
    )

    $folder = Join-Path $Root $ToolFolder

    if ($Pinned) {
        $folders = @(Join-Path $folder $Pinned)
    }
    else {
        $folders = @(Get-ChildItem -LiteralPath $folder -Directory | Sort-Object Name | ForEach-Object { $_.FullName })
    }

    $tools = @()
    foreach ($candidate in $folders) {
        if (Test-Path -LiteralPath (Join-Path $candidate 'tool.psd1')) {
            $tools += Read-Tool -Folder $candidate
        }
    }

    return $tools
}

$script:DpiAware = $false
$script:UiScale = 1.0

function Enable-HighDpi {
    <#
        Windows scales the windows of a process that has not said it
        understands DPI, and scales them as bitmaps -- which is why they come
        out fuzzy on a laptop screen. Saying so has to happen before the
        process owns its first window, and the tool started after the menu
        runs in this same process, so this is where it happens. Entry scripts
        may ask again; a second time changes nothing.

        $UiScale is what is left to do by hand: this process is now told the
        true pixel count, so a size written as 560 has to become 840 at 150%.
    #>
    if ($script:DpiAware) { return }
    $script:DpiAware = $true

    try {
        Add-Type -Namespace Office365ToolsLauncher -Name Display -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool SetProcessDPIAware();
'@ -ErrorAction Stop

        [Office365ToolsLauncher.Display]::SetProcessDPIAware() | Out-Null
    }
    catch {
        # Windows too old to have it, or a machine where compiling is not
        # allowed. Fuzzy is not worth giving up the window over.
        Write-Verbose "Could not ask for DPI awareness: $($_.Exception.Message)"
    }

    try {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop

        $graphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
        $script:UiScale = $graphics.DpiX / 96.0
        $graphics.Dispose()
    }
    catch {
        Write-Verbose "Could not read the screen DPI: $($_.Exception.Message)"
    }
}

function ConvertTo-Pixel {
    param(
        [int]$Length
    )

    return [int][Math]::Round($Length * $script:UiScale)
}

# Windows Forms needs a single-threaded apartment, which Windows PowerShell
# runs in and PowerShell 7 does not. OFFICE365TOOLS_CONSOLE, set to anything,
# asks for the numbered list instead: for a session with no desktop to draw
# on, and for trying the launcher with its input piped in.
function Test-WindowPossible {
    if ($env:OFFICE365TOOLS_CONSOLE) { return $false }
    if (-not [Environment]::UserInteractive) { return $false }

    $apartment = [System.Threading.Thread]::CurrentThread.GetApartmentState()
    return ($apartment -eq [System.Threading.ApartmentState]::STA)
}

# The menu as a window: one button per tool, its title over its description.
# Built and returned unshown. A click closes it with DialogResult OK and the
# tool's index in the form's Tag; Close and Esc close it with Cancel.
function New-ToolWindow {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseShouldProcessForStateChangingFunctions', '',
        Justification = 'Builds a window in memory and does not show it. Nothing outside this process is changed, so -WhatIf would be meaningless.')]
    param(
        [object[]]$Tools
    )

    Enable-HighDpi

    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $margin = ConvertTo-Pixel 16
    $gap = ConvertTo-Pixel 8
    $width = ConvertTo-Pixel 560

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'office365_tools'
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.ShowInTaskbar = $true

    # Without this it can open behind the console window, which looks exactly
    # like nothing happening.
    $form.TopMost = $true
    $form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    $heading = New-Object System.Windows.Forms.Label
    $heading.Text = Get-MenuString 'Menu.Heading'
    $heading.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $heading.AutoSize = $true
    $heading.Location = New-Object System.Drawing.Point($margin, $margin)

    $explain = New-Object System.Windows.Forms.Label
    $explain.Text = Get-MenuString 'Menu.Explain'
    $explain.AutoSize = $true
    $explain.ForeColor = [System.Drawing.SystemColors]::GrayText
    $explain.Location = New-Object System.Drawing.Point(($margin + 2), ($margin + (ConvertTo-Pixel 32)))

    $listTop = $margin + (ConvertTo-Pixel 60)

    # The buttons, top to bottom. Scrolls once there are more than fit on
    # most of the screen, so the Close button never ends up below its edge.
    $list = New-Object System.Windows.Forms.FlowLayoutPanel
    $list.FlowDirection = [System.Windows.Forms.FlowDirection]::TopDown
    $list.WrapContents = $false
    $list.AutoScroll = $true
    $list.Location = New-Object System.Drawing.Point($margin, $listTop)

    $padding = ConvertTo-Pixel 10
    $titleFont = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $wrap = [System.Windows.Forms.TextFormatFlags]::WordBreak
    $maxHeight = [int]([System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Height * 0.6)

    # How tall each tool's two lines are at a given button width.
    $measure = {
        param([int]$ButtonWidth)

        $textWidth = $ButtonWidth - 2 * $padding
        foreach ($entry in $Tools) {
            $titleHeight = [System.Windows.Forms.TextRenderer]::MeasureText([string]$entry['Title'], $titleFont,
                (New-Object System.Drawing.Size($textWidth, 0)), $wrap).Height
            $descriptionHeight = 0
            if ($entry['Description']) {
                $descriptionHeight = [System.Windows.Forms.TextRenderer]::MeasureText([string]$entry['Description'], $form.Font,
                    (New-Object System.Drawing.Size($textWidth, 0)), $wrap).Height
            }
            , @($titleHeight, ($titleHeight + $descriptionHeight + 2 * $padding + (ConvertTo-Pixel 2)))
        }
    }

    # Full width unless that is too tall to fit, in which case the list
    # scrolls and the buttons make room for the scroll bar.
    $buttonWidth = $width
    $heights = @(& $measure $buttonWidth)
    $total = 0
    foreach ($pair in $heights) { $total += $pair[1] + $gap }
    if ($total -gt $maxHeight) {
        $buttonWidth = $width - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - $gap
        $heights = @(& $measure $buttonWidth)
    }

    $listHeight = 0
    for ($i = 0; $i -lt $Tools.Count; $i++) {
        $title = [string]$Tools[$i]['Title']
        $description = [string]$Tools[$i]['Description']
        $titleHeight = $heights[$i][0]

        # A button has one font and one colour for its text, and this wants a
        # bold title over a grey description. So the button gets no text: it
        # draws its own background, border, hover and focus, and the Paint
        # handler draws the two lines on top. Screen readers get them from
        # the accessible name and description.
        $button = New-Object System.Windows.Forms.Button
        $button.Text = ''
        $button.AccessibleName = $title
        $button.AccessibleDescription = $description
        $button.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, $gap)
        $button.Cursor = [System.Windows.Forms.Cursors]::Hand
        $button.Size = New-Object System.Drawing.Size($buttonWidth, $heights[$i][1])
        $button.Tag = @{
            Index       = $i
            Title       = $title
            Description = $description
            TitleFont   = $titleFont
            Padding     = $padding
            TitleHeight = $titleHeight
        }

        $button.Add_Paint({
                param($source, $paint)

                $info = $source.Tag
                $area = $source.ClientRectangle
                $left = $area.Left + $info.Padding
                $top = $area.Top + $info.Padding
                $inner = $area.Width - 2 * $info.Padding

                [System.Windows.Forms.TextRenderer]::DrawText($paint.Graphics, $info.Title, $info.TitleFont,
                    (New-Object System.Drawing.Rectangle($left, $top, $inner, $info.TitleHeight)),
                    [System.Drawing.SystemColors]::ControlText, [System.Windows.Forms.TextFormatFlags]::WordBreak)

                if ($info.Description) {
                    $below = $top + $info.TitleHeight + 2
                    [System.Windows.Forms.TextRenderer]::DrawText($paint.Graphics, $info.Description, $source.Font,
                        (New-Object System.Drawing.Rectangle($left, $below, $inner, ($area.Bottom - $below))),
                        [System.Drawing.SystemColors]::GrayText, [System.Windows.Forms.TextFormatFlags]::WordBreak)
                }
            })

        # FindForm rather than $form: the handler runs when the button is
        # clicked, long after this function has returned.
        $button.Add_Click({
                param($source)

                $owner = $source.FindForm()
                $owner.Tag = $source.Tag.Index
                $owner.DialogResult = [System.Windows.Forms.DialogResult]::OK
            })

        $list.Controls.Add($button)
        $listHeight += $button.Height + $gap
    }

    # The last button's gap is not needed below it, and would make a list
    # that just fits scroll by that much.
    $list.Controls[$list.Controls.Count - 1].Margin = New-Object System.Windows.Forms.Padding(0)
    $list.Size = New-Object System.Drawing.Size($width, ([Math]::Min($listHeight - $gap, $maxHeight)))

    $close = New-Object System.Windows.Forms.Button
    $close.Text = Get-MenuString 'Menu.Close'
    $close.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $close.Size = New-Object System.Drawing.Size((ConvertTo-Pixel 90), (ConvertTo-Pixel 28))
    $closeTop = $listTop + $list.Height + $gap
    $close.Location = New-Object System.Drawing.Point(($margin + $width - $close.Width), $closeTop)

    # Language, bottom left. The label is in both languages so it can be found
    # by someone who cannot read the one in use. Choosing one closes the window
    # with Retry; Select-Tool saves the choice and opens it again in it.
    $languageLabel = New-Object System.Windows.Forms.Label
    $languageLabel.Text = Get-MenuString 'Menu.Language.Label'
    $languageLabel.AutoSize = $true
    $languageLabel.Location = New-Object System.Drawing.Point($margin, ($closeTop + (ConvertTo-Pixel 5)))

    $languageBox = New-Object System.Windows.Forms.ComboBox
    $languageBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    [void]$languageBox.Items.Add((Get-MenuString 'Language.Name.en'))
    [void]$languageBox.Items.Add((Get-MenuString 'Language.Name.de'))
    [void]$languageBox.Items.Add((Get-MenuString 'Language.Follow'))
    $languageBox.Location = New-Object System.Drawing.Point(($margin + (ConvertTo-Pixel 130)), $closeTop)
    $languageBox.Width = ConvertTo-Pixel 150

    # What is saved, not what is in use: "Follow Windows" when nothing is saved.
    $savedLanguage = Read-O365Setting -Name 'language'
    $languageBox.SelectedIndex = 2
    if ($savedLanguage -eq 'en') { $languageBox.SelectedIndex = 0 }
    if ($savedLanguage -eq 'de') { $languageBox.SelectedIndex = 1 }

    $languageBox.Add_SelectionChangeCommitted({
            param($source)

            $owner = $source.FindForm()
            $owner.Tag = 'language:' + @('en', 'de', 'auto')[$source.SelectedIndex]
            $owner.DialogResult = [System.Windows.Forms.DialogResult]::Retry
        })

    # The user guide, between the language box and Close. A click opens it in
    # the default browser and leaves the menu open.
    $docs = New-Object System.Windows.Forms.LinkLabel
    $docs.Text = Get-MenuString 'Menu.Docs.Link'
    $docs.AutoSize = $true
    $docs.Tag = Get-DocumentationUrl -Language $script:LanguageInUse.Language
    $docs.AccessibleDescription = $docs.Tag
    $docs.Location = New-Object System.Drawing.Point(($margin + (ConvertTo-Pixel 300)), ($closeTop + (ConvertTo-Pixel 5)))
    $docs.Add_LinkClicked({
            param($source)

            Start-Process -FilePath $source.Tag
        })

    $form.Controls.AddRange(@($heading, $explain, $list, $languageLabel, $languageBox, $docs, $close))
    $form.CancelButton = $close
    $form.ClientSize = New-Object System.Drawing.Size(($width + 2 * $margin), ($closeTop + $close.Height + $margin))

    $form.Add_Shown({
            param($source)

            $source.Activate()
            $first = $source.Controls | Where-Object { $_ -is [System.Windows.Forms.FlowLayoutPanel] } | Select-Object -First 1
            if ($first -and $first.Controls.Count -gt 0) { $first.Controls[0].Focus() | Out-Null }
        })

    return $form
}

# The numbered list, for where no window can open. L changes the language, as
# the box in the window does.
function Read-ToolFromList {
    param(
        [object[]]$Tools
    )

    $choice = 0
    while ($choice -lt 1 -or $choice -gt $Tools.Count) {
        $display = @(Get-ToolDisplay -Tools $Tools)

        Write-Host ''
        Write-Host ('  ' + (Get-O365LanguageLine -Table $script:Strings -Language $script:LanguageInUse.Language)) -ForegroundColor DarkGray
        Write-Host ''
        Write-Host ('  ' + (Get-MenuString 'Menu.Heading')) -ForegroundColor Cyan
        for ($i = 0; $i -lt $Tools.Count; $i++) {
            Write-Host ('    {0}) {1}' -f ($i + 1), $display[$i].Title)
            if ($display[$i].Description) {
                Write-Host "       $($display[$i].Description)" -ForegroundColor Gray
            }
        }

        Write-Host ''
        Write-Host ('  ' + (Get-MenuString 'Menu.Docs.Line' (Get-DocumentationUrl -Language $script:LanguageInUse.Language))) -ForegroundColor DarkGray
        Write-Host ''
        $answer = "$(Read-Host ('  ' + (Get-MenuString 'Menu.List.Prompt' $Tools.Count)))".Trim()
        if (-not $answer) { $answer = '1' }

        if ($answer -eq 'l') {
            $result = Read-O365LanguageChoice -Table $script:Strings
            if ($result) { Use-MenuLanguageChoice -Choice $result.Choice -Saved $result.Saved }
            $choice = 0
            continue
        }

        $choice = 0
        [void][int]::TryParse($answer, [ref]$choice)
        if ($choice -lt 1 -or $choice -gt $Tools.Count) {
            Clear-O365PendingInput
            Write-Host ('  ' + (Get-MenuString 'Menu.Invalid' $Tools.Count)) -ForegroundColor Yellow
        }
    }

    return $Tools[$choice - 1]
}

function Select-Tool {
    param(
        [object[]]$Tools,
        [string]$Pinned,

        # Set after a tool has run: closing the menu then returns nothing.
        [switch]$Returning
    )

    if ($Pinned) {
        foreach ($entry in $Tools) {
            if ($entry.Name -eq $Pinned) { return $entry }
        }

        Write-Problem -Title (Get-MenuString 'Menu.Pinned.Missing.Title' $Pinned) `
            -Detail (Get-MenuLines 'Menu.Pinned.Missing.Body' "$ToolFolder\$Pinned\tool.psd1" $Root)
        exit $SETUP_PROBLEM
    }

    if ($Tools.Count -eq 0) {
        Write-Problem -Title (Get-MenuString 'Menu.None.Title' "$ToolFolder\") -Detail (Get-MenuLines 'Menu.ShowThis')
        exit $SETUP_PROBLEM
    }

    # Asked even when there is only one tool: a launcher that is not pinned to
    # a tool is the one that shows what there is. A window if one can be had;
    # the numbered list below if not, or if it fails to open. Closed without a
    # choice is an answer, not a failure.
    if (Test-WindowPossible) {
        $opened = $false
        $picked = -1

        # Round again each time the language is changed in the window: it is
        # drawn afresh in the new one.
        $again = $true
        while ($again) {
            $again = $false
            $form = $null

            try {
                $form = New-ToolWindow -Tools @(Get-ToolDisplay -Tools $Tools)
                $result = $form.ShowDialog()
                $opened = $true

                if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
                    $picked = [int]$form.Tag
                }
                elseif ($result -eq [System.Windows.Forms.DialogResult]::Retry) {
                    $choice = ([string]$form.Tag) -replace '^language:', ''
                    $saved = Write-O365Setting -Name 'language' -Value $choice
                    Use-MenuLanguageChoice -Choice $choice -Saved $saved
                    $again = $true
                }
            }
            catch {
                Write-Host ('  ' + (Get-MenuString 'Menu.Window.Failed' $_.Exception.Message)) -ForegroundColor DarkGray
            }
            finally {
                if ($form) { $form.Dispose() }
            }
        }

        if ($picked -ge 0) {
            return $Tools[$picked]
        }

        if ($opened) {
            if ($Returning) { return $null }

            Write-Host ''
            Write-Host ('  ' + (Get-MenuString 'Menu.NothingChosen')) -ForegroundColor Gray
            exit 0
        }
    }

    return (Read-ToolFromList -Tools $Tools)
}
# One tool, from its title to the end of its run. Its exit code is left in
# $script:ToolCode: a function that returned it would capture what the tool
# writes, and the tool's questions with it. A tool that stops unexpectedly says
# so and returns, so what comes next is still asked.
function Invoke-ChosenTool {
    param(
        [object]$Chosen,
        [string]$Folder
    )

    try {
        # The launcher keeps each release in a folder named for its tag, so that
        # name is the version. A checkout is not a release and has none.
        $version = Split-Path -Leaf $Root
        if ($version -cnotmatch '^v\d+\.\d+$') { $version = Get-MenuString 'Menu.NotRelease' }

        $shown = @(Get-ToolDisplay -Tools @($Chosen))[0]

        try { $Host.UI.RawUI.WindowTitle = "$($shown.Title) $version" } catch { Write-Verbose $_ }

        Write-Host ''
        Write-Host "  $($shown.Title) $version" -ForegroundColor Cyan
        Write-Host ('  ' + (Get-MenuString 'Menu.From' $Root)) -ForegroundColor DarkGray

        $entryPath = Join-Path $Chosen.Folder $Chosen.Entry

        # What the person filled in is kept outside the code, in their own
        # folder: it survives the code being fetched afresh and never travels
        # with the program. The first run moves a file found beside the launcher
        # there, such as the one a tool's ZIP came with, or else puts the
        # template there.
        $settingsName = Split-Path -Leaf $Chosen.Settings
        $settingsFolder = Get-O365SettingsFolder
        $settingsPath = Join-Path $settingsFolder $settingsName
        if (-not (Test-Path -LiteralPath $settingsPath)) {
            $null = New-Item -ItemType Directory -Path $settingsFolder -Force
            $beside = Join-Path $here $settingsName
            # Never the template itself, which a launcher in a tool's own folder
            # would find beside it.
            $template = Join-Path $Chosen.Folder $Chosen.Settings

            Write-Host ''
            if ((Test-Path -LiteralPath $beside) -and $beside -ne $template) {
                Move-Item -LiteralPath $beside -Destination $settingsPath
                Write-Host ('  ' + (Get-MenuString 'Menu.Moved' $settingsPath)) -ForegroundColor Cyan
            }
            else {
                Copy-Item -LiteralPath $template -Destination $settingsPath
                Write-Host ('  ' + (Get-MenuString 'Menu.Created' $settingsPath)) -ForegroundColor Cyan
                Write-Host ('  ' + (Get-MenuString 'Menu.Created.Hint')) -ForegroundColor Cyan
            }
        }

        $arguments = @{
            SettingsPath = $settingsPath
            ReportFolder = (Get-O365ReportFolder)
        }

        if ($Folder) {
            $arguments.Folder = $Folder
        }

        # Only when the menu changed the language. Passed always, it would stop
        # the tool's own settings file from naming a language.
        if ($script:ExplicitLanguage) {
            $arguments.Language = $script:ExplicitLanguage
        }

        $global:LASTEXITCODE = 0
        & $entryPath @arguments
        $script:ToolCode = $global:LASTEXITCODE
    }
    catch {
        Write-Problem -Title (Get-MenuString 'Menu.Failed.Title') -Detail @($_.Exception.Message, '', (Get-MenuString 'Menu.ShowThis'))
        $script:ToolCode = $SETUP_PROBLEM
    }
}

# After a tool: the same one again, another one, the menu, or close. Returns the
# tool, 'menu', or nothing to close. Closed also when there is nothing more to
# read, so a run with its input piped in comes to an end.
function Read-NextStep {
    param(
        [object[]]$Tools,
        [object]$Current,
        [bool]$Menu
    )

    $display = @(Get-ToolDisplay -Tools $Tools)
    $choices = @()
    for ($i = 0; $i -lt $Tools.Count; $i++) {
        $label = $display[$i].Title
        if ($Tools[$i].Name -eq $Current.Name) { $label = Get-MenuString 'Menu.Next.Again' $label }
        $choices += @{ Label = $label; Value = $Tools[$i] }
    }
    if ($Menu) { $choices += @{ Label = (Get-MenuString 'Menu.Next.Menu'); Value = 'menu' } }
    $choices += @{ Label = (Get-MenuString 'Menu.Next.Close'); Value = $null }

    Write-Host ''
    Write-Host ('  ' + (Get-MenuString 'Menu.Next.Question')) -ForegroundColor Cyan
    for ($i = 0; $i -lt $choices.Count; $i++) {
        Write-Host ('    {0}) {1}' -f ($i + 1), $choices[$i].Label)
    }

    while ($true) {
        Write-Host ''
        try { $answer = "$(Read-Host ('  ' + (Get-MenuString 'Menu.Next.Prompt' $choices.Count)))".Trim() }
        catch { return $null }

        if (-not $answer -and [Console]::IsInputRedirected) { return $null }

        $number = 0
        if ([int]::TryParse($answer, [ref]$number) -and $number -ge 1 -and $number -le $choices.Count) {
            return $choices[$number - 1].Value
        }
        Clear-O365PendingInput
        Write-Host ('  ' + (Get-MenuString 'Menu.Invalid' $choices.Count)) -ForegroundColor Yellow
    }
}

# Removes the sign-ins kept while the menu was open, if any were.
function Clear-KeptSignIn {
    $kept = Join-Path (Get-O365SettingsFolder) 'signins.json'
    if (-not (Test-Path -LiteralPath $kept)) { return }

    $pwsh = $null
    $onPath = Get-Command -Name 'pwsh.exe' -ErrorAction SilentlyContinue
    if ($onPath) { $pwsh = $onPath.Source }
    if (-not $pwsh) {
        $candidate = Join-Path $env:ProgramFiles 'PowerShell\7\pwsh.exe'
        if (Test-Path -LiteralPath $candidate) { $pwsh = $candidate }
    }
    if (-not $pwsh) { return }

    Write-Host ''
    Write-Host ('  ' + (Get-MenuString 'Menu.SignOut')) -ForegroundColor Gray
    & $pwsh -NoProfile -ExecutionPolicy Bypass -File (Join-Path $Root 'packaging\Clear-SignIn.ps1') -Language $script:LanguageInUse.Language
}

$savedPersist = $env:O365_PERSIST_LOGIN
try {
    $tools = @(Get-ToolSet -Pinned $Tool)
    $chosen = Select-Tool -Tools $tools -Pinned $Tool

    # The tools keep the sign-in, so the next one goes on without the browser.
    $env:O365_PERSIST_LOGIN = '1'

    $script:ToolCode = 0
    $folder = $Dropped
    while ($chosen) {
        Invoke-ChosenTool -Chosen $chosen -Folder $folder
        # A dropped folder is meant for the tool it was dropped on.
        $folder = ''

        $next = Read-NextStep -Tools $tools -Current $chosen -Menu (-not $Tool)
        if ($next -is [string]) { $chosen = Select-Tool -Tools $tools -Returning }
        else { $chosen = $next }
    }

    Clear-KeptSignIn
    exit $script:ToolCode
}
catch {
    # Said in the language in use, if it got that far; English if not.
    $stopped = 'This stopped unexpectedly.'
    $showThis = 'Show this window to whoever sent you this file.'
    if ($script:Strings) {
        $stopped = Get-MenuString 'Menu.Failed.Title'
        $showThis = Get-MenuString 'Menu.ShowThis'
    }

    Write-Problem -Title $stopped -Detail @($_.Exception.Message, '', $showThis)
    exit $SETUP_PROBLEM
}
finally {
    $env:O365_PERSIST_LOGIN = $savedPersist
}
