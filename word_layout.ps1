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
    $paragraphs = [System.Collections.Generic.List[object]]::new()
    $pages = @{}
    $limitations = [System.Collections.Generic.List[string]]::new()
    foreach ($para in $doc.Paragraphs) {
        $range = $para.Range
        if ($range.Information(12)) { continue } # wdWithInTable
        $paragraphs.Add(@{ range=$range; text=$range.Text.TrimEnd([char[]]@(7, 10, 12, 13)); lines=@() })
    }
    $priority = [System.Collections.Generic.HashSet[int]]::new()
    foreach ($number in ($env:DOCXVALIDATOR_WORD_PRIORITY -split ',')) {
        if ($number -match '^\d+$' -and [int]$number -lt $paragraphs.Count) {
            $null = $priority.Add([int]$number)
        }
    }
    $order = @(0..($paragraphs.Count - 1) | Sort-Object -Property @{Expression={ -not $priority.Contains($_) }},
        @{Expression={ $_ }})
    $deadline = [DateTime]::UtcNow.AddSeconds(245)
    foreach ($ordinal in $order) {
        if ([DateTime]::UtcNow -gt $deadline) { $limitations.Add('word-line-timeout'); break }
        $paragraph = $paragraphs[$ordinal]
        $range = $paragraph.range
        $visible = $paragraph.text
        $lines = [System.Collections.Generic.List[object]]::new()
        $inline = $range.InlineShapes
        $shapes = @(for ($n = 1; $n -le $inline.Count; $n++) {
            $shape = $inline.Item($n)
            @{ start = $shape.Range.Start; height = $shape.Height; width = $shape.Width }
        })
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
        if ($shapes.Count -gt 0 -and -not @($lines | Where-Object { $_.kind -eq 'figure' }).Count) {
            foreach ($shape in $shapes) {
                $anchor = $doc.Range($shape.start, $shape.start)
                $physical = [int]$anchor.Information(3)
                $style = $anchor.Sections.Item(1).PageSetup
                $at = Get-Position $anchor $window
                if ($at.y -ge 0 -and $at.x -ge 0) {
                    if (-not $pages.ContainsKey($physical)) {
                        $pages[$physical] = @{physical=$physical; displayed=[int]$anchor.Information(1)
                            width=$style.PageWidth; height=$style.PageHeight; top=$style.TopMargin
                            bottom=$style.PageHeight - $style.BottomMargin}
                    }
                    $lines.Add(@{page=$physical; text=''; y=$at.y; kind='figure'
                        right=[Math]::Min($style.PageWidth, $at.x + $shape.width)
                        bottom=[Math]::Min($style.PageHeight, $at.y + $shape.height)})
                }
            }
        }
        $paragraph.lines = $lines.ToArray()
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
    $payload = @{ paragraphs=@($paragraphs | ForEach-Object { @{ text=$_.text; lines=$_.lines } })
        pages=@($pages.Values | Sort-Object physical)
        limitations=$limitations.ToArray(); engine=('Microsoft Word ' + $word.Version) }
    [IO.File]::WriteAllText($Output, ($payload | ConvertTo-Json -Depth 8 -Compress),
        [Text.UTF8Encoding]::new($false))
} finally {
    if ($null -ne $doc) { $doc.Close([ref]0) }
    $word.Quit([ref]0)
}
