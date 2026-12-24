[CmdletBinding()]
param(
    [ValidateSet('Word', 'Excel', 'PowerPoint')][string[]]$Applications = @('Word', 'Excel', 'PowerPoint'),
    [string]$InstallDirectory
)

$ErrorActionPreference = 'Stop'
if ([Console]::IsOutputRedirected) { [Console]::OutputEncoding = New-Object Text.UTF8Encoding($false) }
$progId = 'FontDock.Connect'
$clsId = '{80FD12DC-293A-468B-BC34-6DDD82176BA3}'
$root = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'FontDock'
$uninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\FontDock'
$previous = Get-ItemProperty -LiteralPath "HKCU:\$uninstallKey" -ErrorAction SilentlyContinue
if (!$InstallDirectory) {
    $InstallDirectory = if ($previous.InstallLocation) { $previous.InstallLocation } else { Join-Path $root 'App' }
}
if ($InstallDirectory -notmatch '^[A-Za-z]:\\') { throw 'Choose an absolute local installation directory.' }
$appRoot = [IO.Path]::GetFullPath($InstallDirectory).TrimEnd('\')
$dataPath = Join-Path $root 'Data'
if ($appRoot -match '^[A-Za-z]:$' -or $appRoot -eq $dataPath -or
    $appRoot.StartsWith($dataPath + '\', [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Choose an installation subfolder outside the FontDock data directory.'
}
$build = Join-Path $PSScriptRoot 'dist\FontDock.dll'
if (-not (Test-Path -LiteralPath $build)) { & (Join-Path $PSScriptRoot 'Build.ps1') }
$release = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full').Release
if ($release -lt 528040) { throw 'FontDock needs .NET Framework 4.8 or later.' }

function Get-OfficeExecutable($Exe) {
    $machineViews = if ([Environment]::Is64BitOperatingSystem) { 'Registry64', 'Registry32' } else { 'Registry32' }
    foreach ($view in $machineViews) {
        $machine = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view)
        try {
            $pathKey = $machine.OpenSubKey("Software\Microsoft\Windows\CurrentVersion\App Paths\$Exe")
            if ($pathKey) {
                try { $path = $pathKey.GetValue('') } finally { $pathKey.Dispose() }
                if ($path -and (Test-Path -LiteralPath $path -PathType Leaf)) { return $path }
            }
            $c2r = $machine.OpenSubKey('Software\Microsoft\Office\ClickToRun\Configuration')
            if ($c2r) {
                try { $installation = $c2r.GetValue('InstallationPath') } finally { $c2r.Dispose() }
                if ($installation) {
                    $path = Join-Path $installation "root\Office16\$Exe"
                    if (Test-Path -LiteralPath $path -PathType Leaf) { return $path }
                }
            }
        } finally { $machine.Dispose() }
    }
}

function Get-OfficeView($Path) {
    $stream = [IO.File]::OpenRead($Path)
    $reader = New-Object IO.BinaryReader($stream)
    try {
        $stream.Position = 0x3c
        $stream.Position = $reader.ReadInt32()
        if ($reader.ReadUInt32() -ne 0x4550) { throw "Invalid Office executable: $Path" }
        switch ($reader.ReadUInt16()) {
            0x014c { return 'Registry32' }
            0x8664 { return 'Registry64' }
            0xaa64 { return 'Registry64' }
            0xa641 { return 'Registry64' }
            0xa64e { return 'Registry64' }
            default { throw "Unsupported Office architecture: $Path" }
        }
    } finally { $reader.Dispose() }
}

function Get-FileSha256($Path) {
    $stream = [IO.File]::OpenRead($Path)
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-', '') }
    finally {
        $algorithm.Dispose()
        $stream.Dispose()
    }
}

$apps = @(
    @{ Name = 'Word'; Executable = 'WINWORD.EXE' }
    @{ Name = 'Excel'; Executable = 'EXCEL.EXE' }
    @{ Name = 'PowerPoint'; Executable = 'POWERPNT.EXE' }
)
$hosts = @(
    foreach ($app in $apps) {
        if ($app.Name -notin $Applications) { continue }
        $path = Get-OfficeExecutable $app.Executable
        if ($path) {
            $version = [Diagnostics.FileVersionInfo]::GetVersionInfo($path)
            if ($version.FileMajorPart -lt 14) { throw "$($app.Name) is older than Office 2010." }
            [pscustomobject]@{ App = $app.Name; Version = $version.FileVersion; View = (Get-OfficeView $path) }
        }
    }
)
if ($hosts.Count -eq 0) { throw 'No supported desktop Office installations were found.' }

$binaryHash = Get-FileSha256 $build
$binaryRoot = Join-Path $appRoot $binaryHash
$installed = Join-Path $binaryRoot 'FontDock.dll'
$uninstall = Join-Path $appRoot 'Uninstall.ps1'
foreach ($path in $appRoot, $binaryRoot) {
    if (Test-Path -LiteralPath $path) {
        $directory = Get-Item -LiteralPath $path -Force
        if (!$directory.PSIsContainer -or ($directory.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "Choose a regular installation directory: $path"
        }
    }
}
foreach ($path in $installed, $uninstall) {
    if (Test-Path -LiteralPath $path) {
        $file = Get-Item -LiteralPath $path -Force
        if ($file.PSIsContainer -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "A FontDock file path is occupied: $path"
        }
    }
}
$uninstallerSource = Join-Path $PSScriptRoot 'Uninstall.ps1'
if ((Test-Path -LiteralPath $uninstall) -and $previous.InstallLocation -ne $appRoot -and
    (Get-FileSha256 $uninstall) -ne (Get-FileSha256 $uninstallerSource)) {
    throw 'An unrelated uninstall script already exists in the selected folder. Choose a dedicated FontDock folder.'
}
New-Item -Path $binaryRoot -ItemType Directory -Force | Out-Null
if (!(Test-Path -LiteralPath $installed) -or (Get-FileSha256 $installed) -ne $binaryHash) {
    Copy-Item -LiteralPath $build -Destination $installed -Force
}
# Some running COM launchers cache an older CodeBase until the next sign-in.
# Refresh only verified FontDock binaries in this user's existing install.
# Replace each directory entry independently, even if two were hard-linked.
if ($previous.InstallLocation -eq $appRoot) {
    $folders = @(Get-ChildItem -LiteralPath $appRoot -Directory | Where-Object {
        $_.Name -match '^[A-F0-9]{64}$' -and !($_.Attributes -band [IO.FileAttributes]::ReparsePoint)
    })
    foreach ($folder in $folders) {
        if ($folder.Name -eq $binaryHash) { continue }
        $old = Join-Path $folder.FullName 'FontDock.dll'
        if (!(Test-Path -LiteralPath $old -PathType Leaf)) { continue }
        if ((Get-Item -LiteralPath $old -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
        $hash = Get-FileSha256 $old
        if ($hash -eq $binaryHash -or $hash -notin $folders.Name) { continue }
        if ([Reflection.AssemblyName]::GetAssemblyName($old).Name -ne 'FontDock') { continue }
        $temp = Join-Path $folder.FullName ([IO.Path]::GetRandomFileName())
        try {
            [IO.File]::Copy($installed, $temp)
            [IO.File]::Replace($temp, $old, [System.Management.Automation.Language.NullString]::Value)
        } catch [IO.IOException] {
            throw "Close Office and retry setup. Could not update the previous FontDock DLL at $old. $($_.Exception.Message)"
        } finally {
            if (Test-Path -LiteralPath $temp -PathType Leaf) { Remove-Item -LiteralPath $temp -Force }
        }
    }
}
Copy-Item -LiteralPath $uninstallerSource -Destination $uninstall -Force
$assembly = [Reflection.AssemblyName]::GetAssemblyName($installed)

function Set-Registration($Registry, $Path, $Values) {
    $key = $Registry.CreateSubKey($Path)
    try {
        foreach ($name in $Values.Keys) { $key.SetValue($name, $Values[$name]) }
    } finally { $key.Dispose() }
}

$nativeView = if ([Environment]::Is64BitOperatingSystem) { 'Registry64' } else { 'Registry32' }
$views = $hosts.View | Sort-Object -Unique
foreach ($view in (@($views) + $nativeView | Sort-Object -Unique)) {
    $user = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
    try {
        if ($view -in $views) {
            $classPath = "Software\Classes\CLSID\$clsId"
            $server = "$classPath\InprocServer32"
            $identity = @{
                Class = $progId
                Assembly = $assembly.FullName
                RuntimeVersion = 'v4.0.30319'
                CodeBase = ([Uri]$installed).AbsoluteUri
            }
            Set-Registration $user $classPath @{ '' = $progId }
            Set-Registration $user "$classPath\ProgId" @{ '' = $progId }
            Set-Registration $user "Software\Classes\$progId" @{ '' = $progId }
            Set-Registration $user "Software\Classes\$progId\CLSID" @{ '' = $clsId }
            Set-Registration $user "$server\$($assembly.Version)" $identity
            Set-Registration $user $server ($identity + @{ '' = 'mscoree.dll'; ThreadingModel = 'Both' })
            # Office can bind to a stale version-specific subkey even when the
            # default server already has the new CodeBase. Keep only our active version.
            $serverKey = $user.OpenSubKey($server, $true)
            try {
                foreach ($child in $serverKey.GetSubKeyNames()) {
                    if ($child -eq $assembly.Version.ToString() -or $child -notmatch '^\d+\.\d+\.\d+\.\d+\z') { continue }
                    $entry = $serverKey.OpenSubKey($child)
                    if (!$entry) { continue }
                    try {
                        $owned = $entry.GetValue('Class') -eq $progId -and $entry.GetValue('Assembly') -like 'FontDock, Version=*' -and $entry.SubKeyCount -eq 0
                    } finally { $entry.Dispose() }
                    if ($owned) { $serverKey.DeleteSubKey($child, $false) }
                }
            } finally { $serverKey.Dispose() }
            foreach ($hostInfo in $hosts | Where-Object View -eq $view) {
                Set-Registration $user "Software\Microsoft\Office\$($hostInfo.App)\Addins\$progId" @{
                    FriendlyName = 'FontDock'
                    Description = 'Shared Chinese and English font favorites for Office.'
                    LoadBehavior = [int]3
                }
            }
        }
        if ($view -eq $nativeView) {
            $windowsPowerShell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
            Set-Registration $user $uninstallKey @{
                DisplayName = 'FontDock'
                URLInfoAbout = 'https://github.com/TsuruHuang/FontDock'
                DisplayVersion = $assembly.Version.ToString(3)
                InstallLocation = $appRoot
                UninstallString = ('"{0}" -NoProfile -ExecutionPolicy RemoteSigned -File "{1}"' -f $windowsPowerShell, $uninstall)
                NoModify = [int]1
                NoRepair = [int]1
            }
        }
    } finally { $user.Dispose() }
}

$hosts | Format-Table -AutoSize
Write-Output "Installed: $installed"
