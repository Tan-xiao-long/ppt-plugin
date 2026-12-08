# Build PowerPoint COM add-in (no Visual Studio / VSTO needed)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$out  = Join-Path $root 'bin'
New-Item -ItemType Directory -Force -Path $out | Out-Null

$sdk = Join-Path $root 'sdk'
if (-not (Test-Path (Join-Path $sdk 'Microsoft.Web.WebView2.Core.dll'))) {
    $ver = '1.0.4370.26'
    $nupkg = Join-Path $env:TEMP "webview2.$ver.nupkg"
    $zip = Join-Path $env:TEMP "webview2.zip"
    if (-not (Test-Path $nupkg)) {
        Invoke-WebRequest -Uri "https://api.nuget.org/v3-flatcontainer/microsoft.web.webview2/$ver/microsoft.web.webview2.$ver.nupkg" -OutFile $nupkg
    }
    Copy-Item $nupkg $zip -Force
    $tmp = Join-Path $env:TEMP 'wv2'
    if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
    Expand-Archive -Path $zip -DestinationPath $tmp -Force
    New-Item -ItemType Directory -Force -Path $sdk | Out-Null
    Copy-Item "$tmp\lib\net462\Microsoft.Web.WebView2.Core.dll" $sdk -Force
    Copy-Item "$tmp\lib\net462\Microsoft.Web.WebView2.WinForms.dll" $sdk -Force
    Copy-Item "$tmp\runtimes\win-x64\native\WebView2Loader.dll" $sdk -Force
    Write-Host "SDK extracted to $sdk"
}

$vsCsc = Get-ChildItem 'C:\Program Files\Microsoft Visual Studio\2022\*\MSBuild\Current\Bin\Roslyn\csc.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
if ($vsCsc) { $csc = $vsCsc.FullName } else { $csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe' }
Write-Host "compiler: $csc"

$refs = @(
    'System.dll',
    'System.Core.dll',
    'System.Drawing.dll',
    'System.Windows.Forms.dll',
    (Join-Path $sdk 'Microsoft.Web.WebView2.Core.dll'),
    (Join-Path $sdk 'Microsoft.Web.WebView2.WinForms.dll')
) | ForEach-Object { "/reference:$_" }

& $csc /nologo /target:library /platform:anycpu /optimize+ "/out:$out\PptAgentAddin.dll" $refs (Join-Path $root 'PptAgentAddin.cs')
if ($LASTEXITCODE -ne 0) { throw "compile failed" }

Copy-Item (Join-Path $sdk '*.dll') $out -Force
Write-Host "built: $out\PptAgentAddin.dll"
Get-ChildItem $out | Select-Object Name, Length | Format-Table -AutoSize
