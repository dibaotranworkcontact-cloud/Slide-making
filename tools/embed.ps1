param([string]$Deck)
$wasRunning = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
$app = New-Object -ComObject PowerPoint.Application
$p = $app.Presentations.Open($Deck, 0, 0, 0)
$tmp = $Deck -replace '\.pptx$', '_embed.pptx'
$p.SaveAs($tmp, 24, -1)
$p.Close()
if (-not $wasRunning) { $app.Quit() }
Move-Item $tmp $Deck -Force
"embedded"
