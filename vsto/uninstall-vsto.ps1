# Remove the VSTO add-in registration (HKCU only).
$ErrorActionPreference = 'Stop'
$key = 'HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PptAgentVsto'
if (Test-Path $key) {
    Remove-Item $key -Recurse -Force
    Write-Host "removed $key"
} else {
    Write-Host "not registered"
}

# optional: re-enable the old floating-window add-in
$old = 'HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PptAgent.Connect'
if (Test-Path $old) {
    Set-ItemProperty -Path $old -Name 'LoadBehavior' -Value 0 -Type DWord
    Write-Host "old COM add-in left disabled ($old)"
}
Write-Host "Restart PowerPoint."
