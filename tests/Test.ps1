[CmdletBinding()]
param([switch]$Office, [switch]$Installed)
$ErrorActionPreference = 'Stop'
Push-Location -LiteralPath $PSScriptRoot
try {
    $dll = (Resolve-Path -LiteralPath '..\dist\FontDock.dll').Path
    if ($Installed) {
        $key = Get-ItemProperty -LiteralPath 'HKCU:\Software\Classes\CLSID\{80FD12DC-293A-468B-BC34-6DDD82176BA3}\InprocServer32'
        $target = ([uri]$key.CodeBase).LocalPath
        $sha = [Security.Cryptography.SHA256]::Create()
        try {
            if ([BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($dll))) -ne
                [BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($target)))) { throw 'Installed DLL and dist differ' }
        } finally { $sha.Dispose() }
        $dll = $target
    }
    Write-Output "Testing $dll"
    $work = Join-Path $PSScriptRoot 'work'
    New-Item -ItemType Directory -Path $work -Force | Out-Null
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
    $ref = '/r:Microsoft.CSharp.dll,System.Core.dll,System.Windows.Forms.dll,System.Drawing.dll,System.IO.Compression.dll,System.IO.Compression.FileSystem.dll,System.Xml.Linq.dll'
    & $compiler /nologo /platform:anycpu /codepage:65001 /warnaserror+ $ref /out:work\Review.exe OfficeTests.cs FormTests.cs
    if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed.' }
    foreach ($arch in 'System32','SysWOW64') {
        $shell = Join-Path $env:WINDIR "$arch\WindowsPowerShell\v1.0\powershell.exe"
        if (!(Test-Path -LiteralPath $shell)) {continue}
        Write-Output "Testing COM $arch"
        & $shell -NoProfile -File .\Lifecycle.ps1 -Dll $dll
        if ($LASTEXITCODE -ne 0) { throw "COM $arch failed" }
    }
    $targets = @('UI')
    if ($Office) { $targets += 'WINWORD','POWERPNT','EXCEL' }
    $flags = @()
    if ($Installed) { $flags += '-installed' }
    foreach ($app in $targets) {
        & .\work\Review.exe $dll $app @flags
        if ($LASTEXITCODE -ne 0) { throw "Failed $app" }
    }
} finally { Pop-Location }
