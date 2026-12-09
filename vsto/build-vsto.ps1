# Build the VSTO add-in. Signing properties must be passed on the command line:
# the Office targets read them before the project PropertyGroup is applied.
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$msbuild = 'C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe'
$thumb = (Get-Content (Join-Path $root 'cert-thumb.txt') -Raw).Trim()

& $msbuild (Join-Path $root 'PowerPointAddIn.csproj') `
    /p:Configuration=Debug /p:Platform=AnyCPU `
    /p:SignManifests=true "/p:CertificateThumbprint=$thumb" `
    /v:minimal /nologo
if ($LASTEXITCODE -ne 0) { throw "VSTO build failed" }
Write-Host "built: $(Join-Path $root 'bin\Debug\PptAgentVsto.vsto')"
