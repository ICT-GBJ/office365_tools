<#
.SYNOPSIS
    Checks that every value in a set of rows actually appears in a PDF.
.DESCRIPTION
    Answers the question a printed list raises and never settles by itself:
    is all of it on there? Not 'did the file get written', not 'does it look
    about the right length' -- is this specific value, from this specific row
    and column, present in the finished document.

    It reads the text back out of the PDF and looks for each rendered cell in
    it. Comparison is deliberately forgiving about shape and unforgiving about
    substance: a value that wrapped across two lines, hyphenated, or was drawn
    with a ligature still counts as present, but a value that was clipped by a
    column boundary, dropped by a page break, or silently truncated does not.

    Two matches are distinguished. A value found in the text with its spacing
    intact is present. A value found only after all whitespace is removed from
    both sides was printed, but broken across lines -- which a wrapping layout
    does routinely, so those are counted in one Info finding rather than
    reported one by one. -ReportWrapped lists them, which is worth doing when
    the column is a reference number someone will retype.

    The attestation line the exporter prints at the end of the document is
    checked too. It carries the row count and a digest of the data, so finding
    it proves the PDF runs to the end of the data rather than stopping at a
    page boundary -- the failure a page count cannot see.

    When the PDF's text cannot be read at all -- an encrypted file, or fonts
    with no /ToUnicode map -- this reports that as a warning and stops. It
    does not report 'no differences found', because it did not look.

    Read-only. It changes nothing and needs no connection: the PDF and the
    rows are both already in hand, so a file from last month can be checked
    against a CSV of what it should have said.
.PARAMETER Path
    The PDF to check.
.PARAMETER Cell
    Pre-rendered cells: objects with Row, Column and Text. This is what
    Export-SpoListPdf passes, so the check runs against the strings that were
    printed rather than a second rendering of the same data.
.PARAMETER Row
    Source objects to check for, when the cells were not rendered here.
.PARAMETER Column
    Property names to check on each -Row object.
.PARAMETER DateFormat
    Date format used when rendering -Row values, which has to match the format
    the PDF was printed with.
.PARAMETER Attestation
    The exact attestation line expected at the end of the document.
.PARAMETER ExpectedRowCount
    Row count the document should attest to.
.PARAMETER Sample
    Check this many rows, chosen at random, instead of all of them. For a very
    long register where a full check is slower than it is worth.
.PARAMETER Link
    Links that should be clickable in the PDF, as objects with Href and,
    optionally, Row and Column. Checked against the document's link
    annotations, which the text pass cannot see: a PDF can read back perfectly
    and still have lost every link.
.PARAMETER ReportWrapped
    Report every value that was printed across a line break, instead of
    counting them in one finding.
.PARAMETER MaxFinding
    Stop reporting individual missing values after this many, and emit one
    finding saying how many more there were. A PDF that failed to render at
    all would otherwise produce a finding per cell.
.PARAMETER NoExternalReader
    Use the built-in PDF reader even if pdftotext is installed.
.PARAMETER AllowHyphenation
    The document hyphenates words at the ends of lines, as a Word document can.
    A value that is not found as it is then counts as found, wrapped, when it is
    there with the hyphens disregarded.
.OUTPUTS
    Office365Tools.Finding objects. None means every value was found.
.EXAMPLE
    Test-SpoPdfContent -Path out/duties.pdf -Row $items -Column Title, Datum, Gefaess
    Checks a PDF against the list items it was made from.
.EXAMPLE
    Import-Csv out/expected.csv | Test-SpoPdfContent -Path out/duties.pdf -Column Title, Datum |
        Export-SpoReport -Path out/verification.html
    Checks last month's PDF against a CSV of what it should contain.
.LINK
    Export-SpoListPdf
.LINK
    Export-SpoReport
#>
function Test-SpoPdfContent {
    [CmdletBinding(DefaultParameterSetName = 'Row')]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,

        [Parameter(Mandatory, ParameterSetName = 'Cell')]
        [AllowEmptyCollection()]
        [object[]]$Cell,

        [Parameter(Mandatory, ParameterSetName = 'Row', ValueFromPipeline)]
        [AllowNull()]
        [psobject]$Row,

        [Parameter(ParameterSetName = 'Row')]
        [string[]]$Column,

        [Parameter(ParameterSetName = 'Row')]
        [string]$DateFormat = 'yyyy-MM-dd',

        [Parameter()]
        [string]$Attestation,

        [Parameter()]
        [int]$ExpectedRowCount = -1,

        [Parameter()]
        [ValidateRange(1, [int]::MaxValue)]
        [int]$Sample,

        [Parameter()]
        [object[]]$Link,

        [Parameter()]
        [switch]$ReportWrapped,

        [Parameter()]
        [ValidateRange(1, 10000)]
        [int]$MaxFinding = 50,

        [Parameter()]
        [switch]$NoExternalReader,

        [Parameter()]
        [switch]$AllowHyphenation
    )

    begin {
        $collected = [System.Collections.Generic.List[object]]::new()
    }

    process {
        if ($PSCmdlet.ParameterSetName -eq 'Row' -and $null -ne $Row) {
            $collected.Add($Row)
        }
    }

    end {
        $target = if (Test-Path -LiteralPath $Path) { (Resolve-Path -LiteralPath $Path).Path } else { $Path }

        if (-not (Test-Path -LiteralPath $Path)) {
            New-SpoFinding -RuleId 'Pdf.Missing' -Severity Error -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.Missing')
            return
        }

        # -------------------------------------------------------------------
        # Turn whatever was passed into one list of cells to look for.
        # -------------------------------------------------------------------
        $cells = if ($PSCmdlet.ParameterSetName -eq 'Cell') {
            @($Cell)
        }
        else {
            $rows = @($collected)
            if ($rows.Count -eq 0) {
                New-SpoFinding -RuleId 'Pdf.NothingToCheck' -Severity Warning -Scope Item -Target $target `
                    -Message (Get-O365String 'Rule.Pdf.NothingToCheck')
                return
            }

            $names = if ($Column) {
                $Column
            }
            else {
                @($rows[0].PSObject.Properties |
                        Where-Object { $_.Name -notlike 'PS*' } |
                        ForEach-Object { $_.Name })
            }

            $built = [System.Collections.Generic.List[object]]::new()
            for ($index = 0; $index -lt $rows.Count; $index++) {
                foreach ($name in $names) {
                    $value = if ($null -ne $rows[$index].PSObject.Properties[$name]) {
                        $rows[$index].PSObject.Properties[$name].Value
                    }
                    else {
                        $null
                    }

                    $text = ConvertTo-SpoCellText -Value $value -DateFormat $DateFormat
                    if (-not [string]::IsNullOrWhiteSpace($text)) {
                        $built.Add([pscustomobject]@{ Row = $index + 1; Column = $name; Text = $text })
                    }
                }
            }
            $built.ToArray()
        }

        if ($Sample -and $cells.Count -gt 0) {
            $rowNumbers = @($cells | ForEach-Object { $_.Row } | Sort-Object -Unique)
            if ($Sample -lt $rowNumbers.Count) {
                $keep = @($rowNumbers | Get-Random -Count $Sample)
                $cells = @($cells | Where-Object { $_.Row -in $keep })
                Write-O365Log (Get-O365String 'Pdf.Test.Sampling' $Sample $rowNumbers.Count) 'Info'
            }
        }

        # -------------------------------------------------------------------
        # Read the document back.
        # -------------------------------------------------------------------
        $read = ConvertFrom-SpoPdfText -Path $Path -NoExternal:$NoExternalReader

        if ($read.Source -eq 'none') {
            New-SpoFinding -RuleId 'Pdf.NotAPdf' -Severity Error -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.NotAPdf') `
                -Detail @{ Note = $read.Note }
            return
        }

        if ($read.PageCount -le 0) {
            New-SpoFinding -RuleId 'Pdf.NoPages' -Severity Error -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.NoPages')
            return
        }

        if (-not $read.Complete) {
            New-SpoFinding -RuleId 'Pdf.NoTextLayer' -Severity Warning -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.NoTextLayer') `
                -Detail @{ Reader = $read.Source; PageCount = $read.PageCount; Note = $read.Note }
            return
        }

        $collapsed = ConvertTo-SpoSearchText -Text $read.Text -KeepSpace
        $stripped = ConvertTo-SpoSearchText -Text $read.Text

        # -------------------------------------------------------------------
        # The end of the document, which is what proves it is all there.
        # -------------------------------------------------------------------
        if ($Attestation) {
            $expected = ConvertTo-SpoSearchText -Text $Attestation
            if (-not $stripped.Contains($expected)) {
                New-SpoFinding -RuleId 'Pdf.TruncatedDocument' -Severity Error -Scope Item -Target $target `
                    -Message (Get-O365String 'Rule.Pdf.TruncatedDocument') `
                    -Detail @{ Expected = $Attestation; PageCount = $read.PageCount }
            }
        }

        if ($ExpectedRowCount -ge 0) {
            $stated = [regex]::Match($stripped, 'rows(\d+)/columns')
            if ($stated.Success -and [int]$stated.Groups[1].Value -ne $ExpectedRowCount) {
                New-SpoFinding -RuleId 'Pdf.RowCountMismatch' -Severity Error -Scope Item -Target $target `
                    -Message (Get-O365String 'Rule.Pdf.RowCountMismatch' $stated.Groups[1].Value $ExpectedRowCount) `
                    -Detail @{ InDocument = [int]$stated.Groups[1].Value; Expected = $ExpectedRowCount }
            }
        }

        # -------------------------------------------------------------------
        # Every value. Identical values are looked for once and reported for
        # each row that holds one.
        # -------------------------------------------------------------------
        $missing = [System.Collections.Generic.List[object]]::new()
        $wrapped = [System.Collections.Generic.List[object]]::new()
        $split = [System.Collections.Generic.List[object]]::new()
        $checked = 0

        foreach ($group in ($cells | Group-Object { ConvertTo-SpoSearchText -Text $_.Text -KeepSpace })) {
            $needle = $group.Name
            if ([string]::IsNullOrEmpty($needle)) { continue }

            $checked += $group.Count

            $found = if ($needle.Length -lt 4) {
                # A short value has to match on its own. Otherwise 'Mai' is
                # 'present' because some other row says 'Maier'.
                [regex]::IsMatch($collapsed, '(?<![\p{L}\p{N}])' + [regex]::Escape($needle) + '(?![\p{L}\p{N}])')
            }
            else {
                $collapsed.Contains($needle)
            }

            if ($found) { continue }

            $loose = ConvertTo-SpoSearchText -Text $group.Group[0].Text
            if ($loose -and $stripped.Contains($loose)) {
                foreach ($item in $group.Group) { $wrapped.Add($item) }
                continue
            }

            # A cell taller than a page continues on the next, with the heading
            # row and the rest of the row in between. Looked for in pieces.
            if ($read.PageCount -gt 1 -and $loose -and (Test-SpoSplitText -Needle $loose -Haystack $stripped -MaxPart $read.PageCount)) {
                foreach ($item in $group.Group) { $split.Add($item) }
                continue
            }

            # A word broken at the end of a line carries a hyphen it does not
            # have in the list. Without any hyphen on either side it matches,
            # on one page or continued on the next.
            if ($AllowHyphenation -and $loose) {
                $bare = $loose.Replace('-', '')
                $page = $stripped.Replace('-', '')
                if ($bare.Length -ge 4 -and ($page.Contains($bare) -or
                        ($read.PageCount -gt 1 -and (Test-SpoSplitText -Needle $bare -Haystack $page -MaxPart $read.PageCount)))) {
                    foreach ($item in $group.Group) { $wrapped.Add($item) }
                    continue
                }
            }

            foreach ($item in $group.Group) { $missing.Add($item) }
        }

        # A miss rate this high is not a list with a few dropped values; it is
        # a reader that could not follow the file's font encoding. Say so,
        # rather than let the caller act on hundreds of false alarms.
        $suspect = $checked -gt 0 -and ($missing.Count / [double]$checked) -gt 0.4

        if ($suspect) {
            New-SpoFinding -RuleId 'Pdf.ExtractionSuspect' -Severity Warning -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.ExtractionSuspect' $missing.Count $checked) `
                -Detail @{ Reader = $read.Source; Missing = $missing.Count; Checked = $checked }
        }

        $reported = 0
        foreach ($item in $missing) {
            if ($reported -ge $MaxFinding) { break }
            $reported++

            New-SpoFinding -RuleId 'Pdf.MissingValue' -Severity Error -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.MissingValue' $item.Row $item.Column) `
                -Detail @{ Row = $item.Row; Column = $item.Column; Value = $item.Text }
        }

        if ($missing.Count -gt $reported) {
            New-SpoFinding -RuleId 'Pdf.MoreMissingValues' -Severity Error -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.MoreMissingValues' ($missing.Count - $reported)) `
                -Detail @{ Total = $missing.Count; Listed = $reported }
        }

        if ($split.Count -gt 0) {
            New-SpoFinding -RuleId 'Pdf.SplitValues' -Severity Info -Scope Item -Target $target `
                -Message (Get-O365String 'Rule.Pdf.SplitValues' $split.Count $checked) `
                -Detail @{ Split = $split.Count; Checked = $checked }
        }

        if ($wrapped.Count -gt 0) {
            if ($ReportWrapped) {
                foreach ($item in ($wrapped | Select-Object -First $MaxFinding)) {
                    New-SpoFinding -RuleId 'Pdf.WrappedValue' -Severity Info -Scope Item -Target $target `
                        -Message (Get-O365String 'Rule.Pdf.WrappedValue' $item.Row $item.Column) `
                        -Detail @{ Row = $item.Row; Column = $item.Column; Value = $item.Text }
                }
            }
            else {
                # Wrapping is what this layout does instead of clipping, so a
                # finding per wrapped cell would bury the ones that matter.
                New-SpoFinding -RuleId 'Pdf.WrappedValues' -Severity Info -Scope Item -Target $target `
                    -Message (Get-O365String 'Rule.Pdf.WrappedValues' $wrapped.Count $checked) `
                    -Detail @{ Wrapped = $wrapped.Count; Checked = $checked }
            }
        }

        # -------------------------------------------------------------------
        # Links, which the text pass cannot see: a clickable link is an
        # annotation over a rectangle, not a string in the content stream. A
        # PDF can therefore read perfectly and still have lost every link.
        # -------------------------------------------------------------------
        $missingLinks = 0
        if ($Link -and @($Link).Count -gt 0) {
            $expected = @($Link | Where-Object { $_ -and $_.PSObject.Properties['Href'] -and $_.Href })
            $actual = @(Get-SpoPdfLink -Path $Path)

            # Compared case-insensitively, without a trailing slash and with the
            # percent-escapes undone: a producer may normalise any of them (a
            # space becomes %20, a host is lower-cased), and none changes where
            # the link goes.
            $normalise = {
                param([string]$Uri)
                $plain = $Uri.Trim()
                try { $plain = [uri]::UnescapeDataString($plain) } catch { Write-Verbose $_.Exception.Message }
                $plain.TrimEnd('/').ToLowerInvariant()
            }
            $present = [System.Collections.Generic.HashSet[string]]::new(
                [string[]]@($actual | ForEach-Object { & $normalise $_ }),
                [System.StringComparer]::Ordinal
            )

            $absent = @($expected | Where-Object { -not $present.Contains((& $normalise $_.Href)) })
            $missingLinks = $absent.Count

            $listed = 0
            foreach ($item in $absent) {
                if ($listed -ge $MaxFinding) { break }
                $listed++

                $where = if ($item.PSObject.Properties['Row'] -and $item.PSObject.Properties['Column']) {
                    "Row $($item.Row), column '$($item.Column)'"
                }
                else {
                    'A link'
                }

                $detail = @{ Href = $item.Href }
                if ($item.PSObject.Properties['Row']) { $detail['Row'] = $item.Row }
                if ($item.PSObject.Properties['Column']) { $detail['Column'] = $item.Column }

                New-SpoFinding -RuleId 'Pdf.MissingLink' -Severity Error -Scope Item -Target $target `
                    -Message (Get-O365String 'Rule.Pdf.MissingLink' $where) `
                    -Detail $detail
            }

            if ($absent.Count -gt $listed) {
                New-SpoFinding -RuleId 'Pdf.MoreMissingLinks' -Severity Error -Scope Item -Target $target `
                    -Message (Get-O365String 'Rule.Pdf.MoreMissingLinks' ($absent.Count - $listed)) `
                    -Detail @{ Total = $absent.Count; Listed = $listed }
            }

            if ($actual.Count -eq 0 -and $expected.Count -gt 0) {
                New-SpoFinding -RuleId 'Pdf.NoLinks' -Severity Error -Scope Item -Target $target `
                    -Message (Get-O365String 'Rule.Pdf.NoLinks' $expected.Count) `
                    -Detail @{ Expected = $expected.Count }
            }
        }

        Write-O365Log (
            (Get-O365String 'Pdf.Test.Checked' $checked $target $missing.Count $wrapped.Count $(if ($Link -and @($Link).Count -gt 0) { (Get-O365String 'Pdf.Test.LinksMissing' $missingLinks) } else { '.' }))
        ) $(if ($missing.Count -gt 0 -or $missingLinks -gt 0) { 'Warning' } else { 'Success' })
    }
}
