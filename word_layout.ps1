param([string]$Source, [string]$Output)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$word = New-Object -ComObject Word.Application
$doc = $null

function Get-Position($range, $window) {
    # wdHorizontalPositionRelativeToPage, wdVerticalPositionRelativeToPage
    $x = $range.Information(5)
    $y = $range.Information(6)
    if ($x -lt 0 -or $y -lt 0) {
        $window.ScrollIntoView($range, $true)
        $x = $range.Information(5)
        $y = $range.Information(6)
    }
    return @{ x = [double]$x; y = [double]$y }
}

try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Open($Source, $false, $true, $false)
    $window = $word.ActiveWindow
    $window.View.Type = 3 # wdPrintView
    $window.View.ShowFieldCodes = $false
    $doc.Repaginate()
    $selection = $word.Selection
    $raw = [System.Collections.Generic.List[object]]::new()
    $pages = @{}
    $limitations = [System.Collections.Generic.List[string]]::new()
    $deadline = [DateTime]::UtcNow.AddSeconds(270)

    foreach ($para in $doc.Paragraphs) {
        if ([DateTime]::UtcNow -gt $deadline) { throw 'Word layout timed out while reading paragraphs' }
        $range = $para.Range
        $visible = $range.Text.TrimEnd([char[]]@(7, 10, 12, 13))
        if ($range.Information(12)) { continue } # wdWithInTable
        $lines = [System.Collections.Generic.List[object]]::new()
        $shapes = @($range.InlineShapes | ForEach-Object { @{ start = $_.Range.Start; height = $_.Height } })
        if (-not [string]::IsNullOrWhiteSpace($visible) -or $shapes.Count -gt 0) {
            $pos = $range.Start
            $paraEnd = $range.End
            while ($pos -lt $paraEnd) {
                $selection.SetRange($pos, $pos)
                $null = $selection.EndKey(5, 1) # wdLine, wdExtend
                $end = [Math]::Min($paraEnd, $selection.End)
                if ($end -le $pos) { $pos++; continue }
                $piece = $doc.Range($pos, $end)
                $text = $piece.Text.TrimEnd([char[]]@(7, 10, 11, 12, 13))
                $start = $doc.Range($pos, $pos)
                $physical = [int]$start.Information(3) # wdActiveEndPageNumber
                if (-not $pages.ContainsKey($physical)) {
                    $displayed = [int]$start.Information(1) # wdActiveEndAdjustedPageNumber
                    $style = $start.Sections.Item(1).PageSetup
                    $pages[$physical] = @{ physical=$physical; displayed=$displayed; width=$style.PageWidth
                        height=$style.PageHeight; top=$style.TopMargin; bottom=$style.PageHeight - $style.BottomMargin }
                }
                $first = Get-Position $start $window
                $kind = 'text'
                $font = [double]$start.Font.Size
                if ($font -le 0 -or $font -gt 144) { $font = 14 }
                $height = $font
                foreach ($shape in $shapes) {
                    if ($shape.start -ge $pos -and $shape.start -lt $end) {
                        $kind = 'figure'
                        $height = [Math]::Max($height, $shape.height)
                    }
                }
                if (-not [string]::IsNullOrWhiteSpace($text) -or $kind -eq 'figure') {
                    $tail = $end - ($piece.Text.Length - $text.TrimEnd().Length)
                    if ($tail -lt $pos) { $tail = $pos }
                    $last = Get-Position ($doc.Range($tail, $tail)) $window
                    if ($tail -gt $pos -and [Math]::Abs($last.y - $first.y) -gt 2) {
                        $last = Get-Position ($doc.Range($tail-1, $tail-1)) $window
                    }
                    if ($first.y -ge 0 -and $last.x -ge 0) {
                        $lines.Add(@{ page=$physical; text=$text; y=$first.y; right=$last.x; kind=$kind
                            bottom=[Math]::Min($pages[$physical].height, $first.y + $height) })
                    }
                }
                $pos = $end
            }
        }
        $raw.Add(@{ text=$visible; lines=$lines.ToArray() })
    }
    $count = [int]$doc.ComputeStatistics(2) # wdStatisticPages
    for ($i = 1; $i -le $count; $i++) {
        if ($pages.ContainsKey($i)) { continue }
        $range = $doc.GoTo([ref]1,[ref]1,[ref]$i)
        if ([int]$range.Information(3) -ne $i) { throw "Cannot identify Word page $i" }
        $style = $range.Sections.Item(1).PageSetup
        $pages[$i] = @{ physical=$i; displayed=[int]$range.Information(1); width=$style.PageWidth
            height=$style.PageHeight; top=$style.TopMargin; bottom=$style.PageHeight - $style.BottomMargin }
    }
    if ($doc.Tables.Count -gt 0 -or $doc.Shapes.Count -gt 0) { $limitations.Add('table-or-floating-shape') }
    $payload = @{ paragraphs=$raw.ToArray(); pages=@($pages.Values | Sort-Object physical)
        limitations=$limitations.ToArray(); engine=('Microsoft Word ' + $word.Version) }
    [IO.File]::WriteAllText($Output, ($payload | ConvertTo-Json -Depth 8 -Compress),
        [Text.UTF8Encoding]::new($false))
} finally {
    if ($null -ne $doc) { $doc.Close([ref]0) }
    $word.Quit([ref]0)
}
