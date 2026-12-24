[CmdletBinding()]
param([ValidatePattern('^[0-9a-fA-F]{64}$')][string]$PackageTestedSha256)

$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $compiler)) { throw '.NET Framework 4.x C# compiler is unavailable.' }
$output = Join-Path $PSScriptRoot 'dist'
New-Item -Path $output -ItemType Directory -Force | Out-Null
$assembly = Join-Path $output 'FontDock.dll'
$license = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot 'LICENSE')).Path
$licenseResource = "/resource:$license,FontDock.LICENSE.txt"
if ($PackageTestedSha256) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $actual = [BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($assembly))).Replace('-', '')
        if ($actual -ne $PackageTestedSha256) { throw 'The tested assembly has changed.' }
    } finally { $sha.Dispose() }
} else {
    $sources = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter '*.cs' -File |
        Sort-Object Name | ForEach-Object FullName)
    $references = '/reference:System.Windows.Forms.dll,System.Drawing.dll,System.Xml.Linq.dll,System.Runtime.Serialization.dll,Microsoft.CSharp.dll'
    $wpf = Join-Path (Split-Path -Parent $compiler) 'WPF'
    $fontReferences = "/reference:$wpf\PresentationCore.dll,$wpf\WindowsBase.dll"
    & $compiler /nologo /target:library /platform:anycpu /optimize+ /codepage:65001 /warnaserror+ $references $fontReferences $licenseResource "/out:$assembly" $sources
    if ($LASTEXITCODE -ne 0) { throw "FontDock compilation failed ($LASTEXITCODE)." }
}
$version = [Reflection.AssemblyName]::GetAssemblyName($assembly).Version
$setup = Join-Path $output 'FontDock-Setup.exe'
$versionSource = Join-Path $output ('FontDock-Setup-' + [Guid]::NewGuid().ToString('N') + '.cs')
try {
    @"
[assembly: System.Reflection.AssemblyVersion("$version")]
[assembly: System.Reflection.AssemblyFileVersion("$version")]
[assembly: System.Reflection.AssemblyTitle("FontDock Setup")]
"@ | Set-Content -LiteralPath $versionSource -Encoding ascii
    $install = Join-Path $PSScriptRoot 'Install.ps1'
    $uninstall = Join-Path $PSScriptRoot 'Uninstall.ps1'
    foreach ($file in $install, $uninstall) {
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$errors)
        if ($errors.Count) { throw "Invalid setup script $file. $($errors[0].Message)" }
    }
    $setupSource = Join-Path $PSScriptRoot 'setup\Setup.cs'
    $resources = @(
        $licenseResource
        "/resource:$assembly,FontDock.Setup.Payload.dll"
        "/resource:$install,FontDock.Setup.Install.ps1"
        "/resource:$uninstall,FontDock.Setup.Uninstall.ps1"
    )
    $setupReferences = '/reference:System.Windows.Forms.dll,System.Drawing.dll'
    & $compiler /nologo /target:winexe /platform:anycpu /optimize+ /codepage:65001 /warnaserror+ $setupReferences "/out:$setup" $resources $setupSource $versionSource
    if ($LASTEXITCODE -ne 0) { throw "FontDock Setup compilation failed ($LASTEXITCODE)." }
} finally {
    Remove-Item -LiteralPath $versionSource -Force -ErrorAction SilentlyContinue
}
$licenseCopy = Join-Path $output 'LICENSE.txt'
Copy-Item -LiteralPath $license -Destination $licenseCopy -Force
Get-Item -LiteralPath $assembly, $setup, $licenseCopy | Select-Object FullName, Length
