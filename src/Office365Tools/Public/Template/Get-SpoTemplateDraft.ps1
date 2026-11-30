<#
.SYNOPSIS
    Reads a list view for a Word template and says what is still to be asked.
.DESCRIPTION
    The first half of filling a template; Export-SpoTemplateDocument is the
    second. The rows of the view are read, and the result names what the
    mapping asks of a person each time:

      Question  one value each: a field, a line, or the title of an item that
                has only sub-items. Default is what the template says, Value
                what the list proposes.
      Entry     blocks filled by hand, each with the parts of one entry.

    A mapping that no longer fits the template or the view stops with what does
    not fit. Nothing is written.
.PARAMETER Library
    Title, URL name, or GUID of the list.
.PARAMETER View
    Title or GUID of a stored view; its filter says which rows are taken.
.PARAMETER TemplatePath
    The template on this computer. Save-SpoTemplate fetches one.
.PARAMETER Mapping
    The mapping, or the path of a file Export-SpoTemplateMapping wrote.
.PARAMETER PageSize
    Items fetched per request when no view filters the list.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplateDraft': Library, View, TemplatePath,
    Mapping, Row, Column, Header, RichText, RowCount, Question, Entry and
    Warning.
.EXAMPLE
    $draft = Get-SpoTemplateDraft -Library Duties -View 'Current season' -TemplatePath $template -Mapping ./letter.xml
    $draft.Question | Format-Table Id, Label, Default, Value
.LINK
    Export-SpoTemplateDocument
#>
function Get-SpoTemplateDraft {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [Alias('List', 'LibraryName')]
        [string]$Library,

        [Parameter()]
        [string]$View,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$TemplatePath,

        [Parameter(Mandatory)]
        $Mapping,

        [Parameter()]
        [ValidateRange(1, 5000)]
        [int]$PageSize = 500
    )

    $wanted = if ($Mapping -is [string]) { Read-SpoTemplateMapping -Path $Mapping } else { ConvertTo-SpoTemplateMapping -InputObject $Mapping }
    $template = Read-SpoWordTemplate -Path $TemplatePath
    $selection = Resolve-SpoListSelection -Library $Library -View $View

    $columns = @($selection.Column | ForEach-Object { [pscustomobject]@{ Name = $_ } })
    $problems = @(Test-SpoTemplateMapping -Mapping $wanted -Place (Get-SpoTemplatePlace -Path $TemplatePath) -Column $columns |
            Where-Object { $_.Severity -eq 'Error' })
    if ($problems.Count -gt 0) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Draft.Mapping' (@($problems.Message) -join ' ')))
    }

    $rows = @(Read-SpoListRow -Selection $selection -PageSize $PageSize)

    $warnings = [System.Collections.Generic.List[string]]::new()
    $levels = @($wanted.Section | ForEach-Object { $_.Block } | Where-Object { $_.Source -eq 'Rows' -and $_.LevelBy } |
            ForEach-Object { $_.LevelBy } | Sort-Object -Unique)
    foreach ($column in $levels) {
        $without = @($rows | Where-Object { -not (Get-SpoWordNumber -Value $_.PSObject.Properties[$column]?.Value).Number }).Count
        if ($without -gt 0) {
            $heading = if ($selection.Header[$column]) { $selection.Header[$column] } else { $column }
            $warning = Get-O365String 'Word.Warning.NoNumber' $without $heading
            Write-O365Log $warning 'Warning'
            $warnings.Add($warning)
        }
    }

    $entries = foreach ($section in $wanted.Section) {
        $there = @($template.Section | Where-Object { $_.Name -eq $section.Name })[0]
        foreach ($block in ($section.Block | Where-Object { $_.Source -eq 'Typed' } | Sort-Object -Property First)) {
            $parts = @(foreach ($line in ($block.Line | Where-Object { -not $_.AsIs } | Sort-Object -Property Index)) {
                    foreach ($part in ($line.Part | Where-Object { $_.Source -eq 'Ask' } | Sort-Object -Property Index)) {
                        $sample = @($there.Line[$line.Index - 1].Part)
                        $text = if ($part.Index -le $sample.Count) { $sample[$part.Index - 1] } else { '' }
                        [pscustomobject]@{ Key = "$($line.Index).$($part.Index)"; Line = $line.Index; Part = $part.Index; Default = $text }
                    }
                })
            if ($parts.Count -eq 0) { continue }
            [pscustomobject]@{ Id = "$($section.Name)|$($block.First)"; Section = $section.Name; First = $block.First; Last = $block.Last; Part = $parts }
        }
    }

    [pscustomobject]@{
        PSTypeName   = 'Office365Tools.TemplateDraft'
        Library      = $selection.List.Title
        View         = $selection.ViewTitle
        TemplatePath = $template.Path
        Mapping      = $wanted
        Row          = $rows
        Column       = @($selection.Column)
        Header       = $selection.Header
        RichText     = @($selection.RichText)
        RowCount     = $rows.Count
        Question     = @(Get-SpoWordQuestion -Template $template -Mapping $wanted -Row $rows -RichText $selection.RichText)
        Entry        = @($entries)
        Warning      = $warnings.ToArray()
    }
}
