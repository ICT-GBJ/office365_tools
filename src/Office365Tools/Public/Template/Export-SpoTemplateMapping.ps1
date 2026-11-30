<#
.SYNOPSIS
    Keeps a mapping in a file, to use it again.
.DESCRIPTION
    Writes the mapping as XML. The file holds the names of places and columns and
    the choices made, no content of the list. It names an organisation's list and
    template all the same, so keep it with your own files; the tool keeps its
    own in %LOCALAPPDATA%\gbj\office365_tools\mappings.

    A colleague can be given a copy.
.PARAMETER Mapping
    The mapping, as Get-SpoTemplateSuggestion or Read-SpoTemplateMapping returns
    it.
.PARAMETER Path
    The file to write. Parent directories are created; a file there is replaced.
.OUTPUTS
    The path written.
.EXAMPLE
    Export-SpoTemplateMapping -Mapping $mapping -Path ./letter.xml
.LINK
    Read-SpoTemplateMapping
#>
function Export-SpoTemplateMapping {
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Low')]
    [OutputType([string])]
    param(
        [Parameter(Mandatory, Position = 0)]
        $Mapping,

        [Parameter(Mandatory, Position = 1)]
        [ValidateNotNullOrEmpty()]
        [string]$Path
    )

    $what = ConvertTo-SpoTemplateMapping -InputObject $Mapping
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if (-not $PSCmdlet.ShouldProcess($full, (Get-O365String 'Word.Mapping.Save'))) { return }

    $document = [System.Xml.XmlDocument]::new()
    $null = $document.AppendChild($document.CreateXmlDeclaration('1.0', 'utf-8', $null))

    $flag = { param([bool]$Value) if ($Value) { 'true' } else { '' } }
    $add = {
        param($Parent, [string]$Name, [System.Collections.IDictionary]$Attribute)
        $element = $document.CreateElement($Name)
        foreach ($key in $Attribute.Keys) {
            if ("$($Attribute[$key])" -ne '') { $element.SetAttribute($key, "$($Attribute[$key])") }
        }
        $Parent.AppendChild($element)
    }

    $root = & $add $document 'TemplateMapping' ([ordered]@{ version = '1'; fileName = $what.FileName; dateFormat = $what.DateFormat; listAtEnd = (& $flag $what.ListAtEnd) })
    foreach ($column in $what.LeftOut) { $null = & $add $root 'LeftOut' @{ column = $column } }
    foreach ($field in $what.Field) {
        $null = & $add $root 'Field' ([ordered]@{ name = $field.Name; source = $field.Source; column = $field.Column; confirm = (& $flag $field.Confirm) })
    }
    foreach ($section in $what.Section) {
        $sectionElement = & $add $root 'Section' ([ordered]@{ name = $section.Name; fingerprint = $section.Fingerprint; ask = ($section.Ask -join ',') })
        foreach ($block in $section.Block) {
            $blockElement = & $add $sectionElement 'Block' ([ordered]@{ first = $block.First; last = $block.Last; source = $block.Source; levelBy = $block.LevelBy })
            foreach ($column in $block.SortBy) { $null = & $add $blockElement 'SortBy' @{ column = $column } }
            foreach ($level in $block.Level) { $null = & $add $blockElement 'Level' ([ordered]@{ number = $level.Number; line = $level.Line }) }
            foreach ($line in $block.Line) {
                $lineElement = & $add $blockElement 'Line' ([ordered]@{ index = $line.Index; asIs = (& $flag $line.AsIs) })
                foreach ($part in $line.Part) {
                    $null = & $add $lineElement 'Part' ([ordered]@{ index = $part.Index; source = $part.Source; column = $part.Column })
                }
            }
        }
    }

    $directory = Split-Path -Parent $full
    if ($directory -and -not (Test-Path -LiteralPath $directory)) { $null = New-Item -Path $directory -ItemType Directory -Force }

    $settings = [System.Xml.XmlWriterSettings]::new()
    $settings.Indent = $true
    $writer = [System.Xml.XmlWriter]::Create($full, $settings)
    try { $document.Save($writer) }
    finally { $writer.Dispose() }

    return $full
}
