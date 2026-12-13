# Simple Sheets installer: no admin rights needed.
# Usage (from the folder containing SimpleSheets.exe):
#   powershell -ExecutionPolicy Bypass -File install.ps1            # install
#   powershell -ExecutionPolicy Bypass -File install.ps1 -Uninstall # remove
param([switch]$Uninstall)

$ErrorActionPreference = "Stop"
$dir      = Join-Path $env:LOCALAPPDATA "Programs\SimpleSheets"
$exe      = Join-Path $dir "SimpleSheets.exe"
$shortcut = Join-Path ([Environment]::GetFolderPath("Programs")) "Simple Sheets.lnk"
$desktop  = Join-Path ([Environment]::GetFolderPath("Desktop")) "Simple Sheets.lnk"
$appKey   = "HKCU:\Software\Classes\Applications\SimpleSheets.exe"
$progId   = "SimpleSheets.Spreadsheet"
$exts     = ".xlsx", ".xlsm", ".xls", ".csv"

if ($Uninstall) {
    Get-Process SimpleSheets -ErrorAction SilentlyContinue | Stop-Process -Force
    Remove-Item $dir, $shortcut, $desktop, $appKey, "HKCU:\Software\Classes\$progId" -Recurse -Force -ErrorAction SilentlyContinue
    foreach ($e in $exts) {
        Remove-ItemProperty "HKCU:\Software\Classes\$e\OpenWithProgids" -Name $progId -ErrorAction SilentlyContinue
    }
    Write-Host "Simple Sheets removed."
    return
}

$src = Join-Path $PSScriptRoot "SimpleSheets.exe"
if (-not (Test-Path $src)) { throw "SimpleSheets.exe not found next to install.ps1" }

New-Item -ItemType Directory -Force $dir | Out-Null
Get-Process SimpleSheets -ErrorAction SilentlyContinue | Stop-Process -Force
Copy-Item $src $exe -Force

# Start menu + desktop shortcuts
$ws = New-Object -ComObject WScript.Shell
foreach ($lnk in $shortcut, $desktop) {
    $s = $ws.CreateShortcut($lnk); $s.TargetPath = $exe; $s.WorkingDirectory = $dir; $s.Save()
}

# Show up in right-click > "Open with" for spreadsheet files
$cmd = "`"$exe`" `"%1`""
New-Item -Force "$appKey\shell\open\command" | Out-Null
Set-ItemProperty "$appKey\shell\open\command" -Name "(default)" -Value $cmd
Set-ItemProperty $appKey -Name "FriendlyAppName" -Value "Simple Sheets"
New-Item -Force "HKCU:\Software\Classes\$progId\shell\open\command" | Out-Null
Set-ItemProperty "HKCU:\Software\Classes\$progId" -Name "(default)" -Value "Spreadsheet"
Set-ItemProperty "HKCU:\Software\Classes\$progId\shell\open\command" -Name "(default)" -Value $cmd
foreach ($e in $exts) {
    New-Item -Force "HKCU:\Software\Classes\$e\OpenWithProgids" | Out-Null
    New-ItemProperty "HKCU:\Software\Classes\$e\OpenWithProgids" -Name $progId -Value "" -PropertyType String -Force | Out-Null
}

Write-Host "Installed to $dir"
Write-Host "To make it the default: right-click any .xlsx/.csv file > Open with > Choose another app >"
Write-Host "pick 'Simple Sheets' and tick 'Always use this app'."
