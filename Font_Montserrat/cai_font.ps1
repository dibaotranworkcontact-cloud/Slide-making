# Installs the Montserrat files in this folder for the current Windows user (no admin needed)
$dest = Join-Path $env:LOCALAPPDATA "Microsoft\Windows\Fonts"
New-Item -ItemType Directory -Force $dest | Out-Null
$key = "HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Fonts"
if (-not (Test-Path $key)) { New-Item -Path $key | Out-Null }
Add-Type -Name Gdi -Namespace Win32 -MemberDefinition '[DllImport("gdi32.dll", CharSet = CharSet.Unicode)] public static extern int AddFontResource(string path);'
Add-Type -Name User -Namespace Win32 -MemberDefinition '[DllImport("user32.dll")] public static extern IntPtr SendMessageTimeout(IntPtr h, uint m, IntPtr w, IntPtr l, uint f, uint t, out IntPtr r);'
foreach ($f in Get-ChildItem $PSScriptRoot -Filter Montserrat-*.ttf) {
    $target = Join-Path $dest $f.Name
    Copy-Item $f.FullName $target -Force
    Set-ItemProperty -Path $key -Name ($f.BaseName.Replace("-", " ") + " (TrueType)") -Value $target
    [void][Win32.Gdi]::AddFontResource($target)
    "Installed $($f.Name)"
}
$r = [IntPtr]::Zero
[void][Win32.User]::SendMessageTimeout([IntPtr]0xffff, 0x1D, [IntPtr]::Zero, [IntPtr]::Zero, 2, 1000, [ref]$r)
"DONE"
