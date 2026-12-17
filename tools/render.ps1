param([string]$Deck, [string]$Out)
New-Item -ItemType Directory -Force $Out | Out-Null
$wasRunning = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
$app = New-Object -ComObject PowerPoint.Application
$p = $app.Presentations.Open($Deck, -1, 0, 0)
$i = 1
foreach ($s in $p.Slides) { $s.Export((Join-Path $Out ("s{0:d2}.png" -f $i)), "PNG", 1280, 720); $i++ }
$p.Close()
if (-not $wasRunning) { $app.Quit() }
"rendered $($i - 1)"
