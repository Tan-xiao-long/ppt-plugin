# Register the PowerPoint add-in under HKCU (no admin required)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$dll  = Join-Path $root 'bin\PptAgentAddin.dll'
if (-not (Test-Path $dll)) { throw "run build.ps1 first: $dll" }

$guid  = '7C3E9A21-5B4D-4E8A-9F61-2D7B8C0A4E13'
$class = 'PptAgent.Connect'
$asm   = 'PptAgentAddin, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'

$clsid = "HKCU:\Software\Classes\CLSID\{$guid}"
New-Item -Path "$clsid\InprocServer32" -Force | Out-Null
Set-ItemProperty -Path "$clsid\InprocServer32" -Name '(default)' -Value 'C:\Windows\System32\mscoree.dll'
Set-ItemProperty -Path "$clsid\InprocServer32" -Name 'ThreadingModel' -Value 'Both'
Set-ItemProperty -Path "$clsid\InprocServer32" -Name 'Class' -Value $class
Set-ItemProperty -Path "$clsid\InprocServer32" -Name 'Assembly' -Value $asm
Set-ItemProperty -Path "$clsid\InprocServer32" -Name 'RuntimeVersion' -Value 'v4.0.30319'
Set-ItemProperty -Path "$clsid\InprocServer32" -Name 'CodeBase' -Value ('file:///' + $dll.Replace('\', '/'))
New-Item -Path "$clsid\ProgID" -Force | Out-Null
Set-ItemProperty -Path "$clsid\ProgID" -Name '(default)' -Value $class

# ProgID -> CLSID mapping (required when COM creates the object by ProgID)
$progidKey = "HKCU:\Software\Classes\$class"
New-Item -Path "$progidKey\CLSID" -Force | Out-Null
Set-ItemProperty -Path "$progidKey" -Name '(default)' -Value 'PPT Agent'
Set-ItemProperty -Path "$progidKey\CLSID" -Name '(default)' -Value "{$guid}"

$addins = 'HKCU:\Software\Microsoft\Office\PowerPoint\Addins\PptAgent.Connect'
New-Item -Path $addins -Force | Out-Null
Set-ItemProperty -Path $addins -Name 'FriendlyName' -Value 'PPT Agent'
Set-ItemProperty -Path $addins -Name 'Description' -Value 'AI sidebar for the current presentation'
Set-ItemProperty -Path $addins -Name 'LoadBehavior' -Value 3 -Type DWord
Set-ItemProperty -Path $addins -Name 'CommandLineSafe' -Value 0 -Type DWord

Write-Host "registered: $class"
Write-Host "  CLSID  $clsid"
Write-Host "  Add-in $addins"

# store project root and python for the add-in to launch the local service
$rootKey = 'HKCU:\Software\PPTAgent'
New-Item -Path $rootKey -Force | Out-Null
$projectRoot = Split-Path -Parent $root
$python = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $python) { $python = 'python' }
Set-ItemProperty -Path $rootKey -Name 'Root' -Value $projectRoot
Set-ItemProperty -Path $rootKey -Name 'Python' -Value $python
Write-Host "  Root   $projectRoot"
Write-Host "  Python $python"
Write-Host "Restart PowerPoint to load it. Run uninstall.ps1 to remove."
