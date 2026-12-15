<#
.SYNOPSIS
    Reads a Word document's placeholders and the list view that fills them.
.DESCRIPTION
    Says what will happen before anything is written; Export-SpoTemplateDocument
    writes it. The placeholders are matched to the columns of the list, the rows
    of the view are read, and the result tells which columns the document shows,
    which are written below each item because it names them nowhere, which items
    need a title because the list holds only their sub-items, and which fields
    of the document are still empty.

    A document whose placeholders name no column, that has no block, or whose
    markers do not belong together stops here with what is wrong. Nothing is
    written.

    Placeholders, typed into the document in Word:

      {{Subject}}              the value of the column with that heading
      {{Day:dd.MM.yyyy}}       the value written in a format
      {{#each row}} ... {{/each}}
                               the lines between are repeated for every row
      {{#each row; level from No.; sorted by Day}}
                               numbers such as 4 and 4.1 choose the heading
      {{#each row; only where Files}}
                               only the rows that have a value in that column
      {{#if Status}} ... {{#else}} ... {{/if}}
                               lines for a row that has a value in that column,
                               and else those after {{#else}}
      {{#if rows}} ... {{/if}} what stands around a block, only if it has rows
      {{#without Created}}     a column that is not to be in the document
      {{#empty n/a}}           a text that stands for no value, in every column

    In German: {{#leer}}, {{#je Zeile}}, {{/je}}, "Ebene aus", "sortiert nach", "nur wo",
    {{#wenn}}, {{#sonst}}, {{/wenn}}, "Zeilen" and {{#ohne}}.
.PARAMETER Library
    Title, URL name, or GUID of the list.
.PARAMETER View
    Title or GUID of a stored view; its filter says which rows are taken.
.PARAMETER Path
    The document on this computer, a .docx or .dotx.
.PARAMETER PageSize
    Items fetched per request when no view filters the list.
.OUTPUTS
    PSCustomObject 'Office365Tools.TemplateDraft': Library, View, Path, Row,
    RowCount, Column, Header, RichText, Field (every column a placeholder can
    name), Read (the columns read), Block (the columns, levels, sort and filter
    of each block), Outside, Below, LeftOut, Parent (numbers that need a title),
    Unfilled, Warning, Absent (columns the document leaves out that the view
    does not have, which is no fault), Empty (the texts that stand for no value)
    and ItemLink (the address of the page of one item, with {ID}).
.EXAMPLE
    $draft = Get-SpoTemplateDraft -Library Duties -View 'Current season' -Path ./Letter.docx
    $draft | Format-List Block, Below, Parent, Unfilled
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
        [string]$Path,

        [Parameter()]
        [ValidateRange(1, 5000)]
        [int]$PageSize = 500
    )

    # What is wrong with the document is said before the list is read.
    $document = Read-SpoWordDocument -Path $Path
    $plan = Get-SpoWordPlan -Document $document
    if ($plan.Problem.Count -gt 0) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Template.Problems' ($plan.Problem -join ' ')))
    }
    if ($plan.Block.Count -eq 0) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Template.NoBlock'))
    }

    $selection = Resolve-SpoListSelection -Library $Library -View $View
    $columns = @(Get-SpoWordColumn -Selection $selection)
    $resolved = Resolve-SpoWordPlan -Plan $plan -Column $columns
    if ($resolved.Problem.Count -gt 0) {
        throw [System.InvalidOperationException]::new((Get-O365String 'Word.Template.Problems' ($resolved.Problem -join ' ')))
    }

    # What the document leaves out and the view does not have is no fault.
    $absent = @($resolved.Absent)
    if ($absent.Count -gt 0) { Write-O365Log (Get-O365String 'Word.Info.LeftOutAbsent' ($absent -join ', ')) 'Info' }

    # The view's columns, and any other the document names.
    $named = @(Get-SpoWordNamedColumn -Resolved $resolved)
    $also = @($named | Where-Object { $_ -notin $selection.Column })
    $rows = @(Read-SpoListRow -Selection $selection -PageSize $PageSize -Also $also)

    $heading = { param([string]$Name) if ($selection.Header[$Name]) { $selection.Header[$Name] } else { $Name } }
    $blocks = @(Get-SpoWordBlockShape -Document $document -Plan $plan -Resolved $resolved)
    $placement = Get-SpoWordPlacement -Plan $plan -Resolved $resolved -Block $blocks -Column $selection.Column

    $warnings = [System.Collections.Generic.List[string]]::new()
    foreach ($column in @($blocks | ForEach-Object { $_.LevelBy } | Where-Object { $_ } | Select-Object -Unique)) {
        $without = @($rows | Where-Object { -not (Get-SpoWordNumber -Value $_.PSObject.Properties[$column]?.Value).Number }).Count
        if ($without -gt 0) {
            $warning = Get-O365String 'Word.Warning.NoNumber' $without (& $heading $column)
            Write-O365Log $warning 'Warning'
            $warnings.Add($warning)
        }
    }

    Initialize-SpoWordEmptyMark -Mark $plan.Empty
    $parents = foreach ($block in ($blocks | Where-Object { $_.LevelBy -and $_.Deepest -gt 1 })) {
        Get-SpoWordRowOrder -Row $rows -LevelBy $block.LevelBy -SortBy $block.SortBy -Deepest $block.Deepest `
            -Where $block.Where -RichText $selection.RichText |
            Where-Object { $null -eq $_.Row } | ForEach-Object { $_.Number }
    }
    Initialize-SpoWordEmptyMark -Mark @()

    [pscustomobject]@{
        PSTypeName = 'Office365Tools.TemplateDraft'
        Library    = $selection.List.Title
        View       = $selection.ViewTitle
        Path       = $document.Path
        Row        = $rows
        RowCount   = $rows.Count
        Column     = @($selection.Column)
        Header     = $selection.Header
        RichText   = @($selection.RichText)
        Field      = $columns
        Read       = @(@($selection.Column) + $also)
        Block      = @(foreach ($block in $blocks) {
                [pscustomobject]@{
                    Column  = @($block.Column | Select-Object -Unique | ForEach-Object { & $heading $_ })
                    LevelBy = $(if ($block.LevelBy) { & $heading $block.LevelBy } else { '' })
                    SortBy  = @($block.SortBy | Where-Object { $_ } | ForEach-Object { & $heading $_ })
                    Where   = @($block.Where | Where-Object { $_ } | ForEach-Object { & $heading $_ })
                    Level   = $block.Deepest
                }
            })
        Outside    = @($plan.Value | Where-Object { $_.Block -eq 0 } | ForEach-Object { & $heading $resolved.Value[$_.Body].Column } | Select-Object -Unique)
        Below      = @($placement.Unplaced | ForEach-Object { & $heading $_ })
        LeftOut    = @($resolved.Without | ForEach-Object { & $heading $_ })
        Absent     = $absent
        Empty      = @($plan.Empty)
        # Where one item of the list is shown, with {ID} for its number.
        ItemLink   = Get-SpoItemLinkTemplate -List $selection.List
        Parent     = @($parents | Select-Object -Unique)
        Unfilled   = @(Get-SpoWordUnfilled -Document $document)
        Warning    = $warnings.ToArray()
    }
}
