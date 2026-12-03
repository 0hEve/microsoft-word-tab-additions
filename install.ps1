# Installs the "Tabs" add-in into Microsoft Word for Windows.
# Usage (PowerShell): irm https://0heve.github.io/microsoft-word-tab-additions/install.ps1 | iex
$ErrorActionPreference = "Stop"
$dir = Join-Path $env:LOCALAPPDATA "WordTabAdditions"
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$file = Join-Path $dir "manifest.xml"
Invoke-WebRequest "https://0heve.github.io/microsoft-word-tab-additions/manifest.xml" -OutFile $file
$key = "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer"
New-Item -Force -Path $key | Out-Null
Set-ItemProperty -Path $key -Name "90e021f8-3d82-4a67-8107-1c806419ba67" -Value $file
Write-Host "Done. Restart Word, then click Tabs on the Home tab."
