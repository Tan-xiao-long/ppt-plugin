# Register the VSTO add-in (HKCU only) and disable the old COM add-in.
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$manifest = Join-Path $root 'bin\Debug\PptAgentVsto.vsto'
if (-not (Test-Path $manifest)) { throw "run build-vsto.ps1 first: $manifest" }

$uri = 'file:///' + $manifest.Replace('\', '/') + '|vstolocal'

$key = 'HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PptAgentVsto'
New-Item -Path $key -Force | Out-Null
Set-ItemProperty -Path $key -Name 'Description' -Value 'AI sidebar for the current presentation'
Set-ItemProperty -Path $key -Name 'FriendlyName' -Value 'PPT Agent (VSTO)'
Set-ItemProperty -Path $key -Name 'LoadBehavior' -Value 3 -Type DWord
Set-ItemProperty -Path $key -Name 'Manifest' -Value $uri

# The old floating-window add-in must not load at the same time.
$old = 'HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PptAgent.Connect'
if (Test-Path $old) {
    Set-ItemProperty -Path $old -Name 'LoadBehavior' -Value 0 -Type DWord
    Write-Host "disabled old COM add-in"
}

Write-Host "registered VSTO add-in"
Write-Host "  key      $key"
Write-Host "  manifest $uri"
Write-Host "Restart PowerPoint to load it."
