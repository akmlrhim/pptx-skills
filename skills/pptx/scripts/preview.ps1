param([Parameter(Mandatory)][string]$File)

$ErrorActionPreference = "Stop"
$folder = Split-Path -Parent $File
$wasRunning = Get-Process POWERPNT -ErrorAction SilentlyContinue
$app = New-Object -ComObject PowerPoint.Application
$deck = $null
try {
    # Open a hidden, read-only copy of the just-built deck.
    $deck = $app.Presentations.Open($File, -1, -1, 0)
    foreach ($slide in $deck.Slides) {
        $n = $slide.SlideIndex
        $slide.Export((Join-Path $folder "$n.png"), "PNG", 1920, 1080)
        foreach ($shape in $slide.Shapes) {
            if ($shape.HasTextFrame -ne -1 -or $shape.TextFrame.HasText -ne -1) { continue }
            $text = $shape.TextFrame.TextRange
            if ($text.BoundWidth -gt $shape.Width + 2 -or $text.BoundHeight -gt $shape.Height + 2) {
                throw "Slide $n, text exceeds its box: $($shape.Name) ($($text.BoundWidth) x $($text.BoundHeight) pt)."
            }
        }
    }
} finally {
    if ($null -ne $deck) { $deck.Close() }
    if (!$wasRunning -and $app.Presentations.Count -eq 0) { $app.Quit() }
}
