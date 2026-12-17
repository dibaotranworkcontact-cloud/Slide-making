param([string]$Deck, [string]$Out)
$wasRunning = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
$app = New-Object -ComObject PowerPoint.Application
$p = $app.Presentations.Open($Deck, -1, 0, 0)
$p.SaveAs($Out, 32)
$p.Close()
if (-not $wasRunning) { $app.Quit() }
"pdf ok"
