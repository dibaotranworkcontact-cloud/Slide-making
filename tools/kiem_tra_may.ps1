# Kiểm tra máy đã đủ điều kiện sửa và render slide Yên Tử chưa.
# Chạy:  powershell -NoProfile -ExecutionPolicy Bypass -File tools\kiem_tra_may.ps1
# Thêm -CaiDat để tự cài python-pptx và font Montserrat (chỉ cho tài khoản Windows hiện tại).
param([switch]$CaiDat)
$root = Split-Path -Parent $PSScriptRoot
$ok = $true
function Kq($ten, $dat, $ghi) {
    if ($dat) { Write-Host ("[OK]   " + $ten + " " + $ghi) -ForegroundColor Green }
    else { Write-Host ("[THIẾU] " + $ten + " " + $ghi) -ForegroundColor Red; $script:ok = $false }
}

# 1. Python
$py = Get-Command python -ErrorAction SilentlyContinue
Kq "Python" ([bool]$py) ($(if ($py) { (& python --version 2>&1) } else { "- cài từ python.org hoặc Anaconda" }))

# 2. python-pptx
$hasPptx = $false
if ($py) { & python -c "import pptx" 2>$null; $hasPptx = ($LASTEXITCODE -eq 0) }
if ($py -and -not $hasPptx -and $CaiDat) { & python -m pip install python-pptx; & python -c "import pptx" 2>$null; $hasPptx = ($LASTEXITCODE -eq 0) }
Kq "python-pptx" $hasPptx "(nếu thiếu: chạy lại với -CaiDat)"

# 3. PowerPoint
$ppt = $false
try { $a = New-Object -ComObject PowerPoint.Application; $ppt = $true; $a.Quit() } catch {}
Kq "PowerPoint" $ppt "(cần để render ảnh slide)"

# 4. Font Montserrat
$fonts = @(Get-ChildItem "$env:LOCALAPPDATA\Microsoft\Windows\Fonts","$env:WINDIR\Fonts" -Filter "Montserrat*" -ErrorAction SilentlyContinue)
if ($fonts.Count -eq 0 -and $CaiDat) {
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root "Font_Montserrat\cai_font.ps1")
    $fonts = @(Get-ChildItem "$env:LOCALAPPDATA\Microsoft\Windows\Fonts","$env:WINDIR\Fonts" -Filter "Montserrat*" -ErrorAction SilentlyContinue)
}
Kq "Font Montserrat" ($fonts.Count -gt 0) "(nếu thiếu: chạy lại với -CaiDat)"

# 5. File slide
$deck = Join-Path $root "Slide_YenTu_Nhom10.pptx"
Kq "File slide" (Test-Path $deck) $deck

# 6. Thử render thật
if ($ok) {
    $out = Join-Path $env:TEMP "yentu_thu_render"
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "render.ps1") -Deck $deck -Out $out
    $n = @(Get-ChildItem $out -Filter "s*.png" -ErrorAction SilentlyContinue).Count
    Kq "Thử render" ($n -ge 14) "($n ảnh trong $out, cần đủ 14)"
}
if ($ok) { Write-Host "Máy đã sẵn sàng." -ForegroundColor Green } else { Write-Host "Máy chưa đủ, xem các dòng THIẾU ở trên." -ForegroundColor Yellow }
