[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$progId = 'FontDock.Connect'
$clsId = '{80FD12DC-293A-468B-BC34-6DDD82176BA3}'
$root = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'FontDock'
$uninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\FontDock'
$views = if ([Environment]::Is64BitOperatingSystem) { 'Registry64', 'Registry32' } else { 'Registry32' }
$entry = Get-ItemProperty -LiteralPath "HKCU:\$uninstallKey" -ErrorAction SilentlyContinue
$appRoot = $entry.InstallLocation
if (!$appRoot) {
    Write-Output 'FontDock is not installed for this user.'
    return
}
$dataPath = Join-Path $root 'Data'
$appRoot = [IO.Path]::GetFullPath($appRoot).TrimEnd('\')
if ($appRoot -notmatch '^[A-Za-z]:\\' -or $appRoot -eq $dataPath -or
    $appRoot.StartsWith($dataPath + '\', [StringComparison]::OrdinalIgnoreCase)) {
    throw 'FontDock installation directory could not be verified.'
}
foreach ($view in $views) {
    $user = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
    try {
        foreach ($app in 'Word', 'Excel', 'PowerPoint') {
            $user.DeleteSubKeyTree("Software\Microsoft\Office\$app\Addins\$progId", $false)
        }
        $user.DeleteSubKeyTree("Software\Classes\$progId", $false)
        $user.DeleteSubKeyTree("Software\Classes\CLSID\$clsId", $false)
    } finally { $user.Dispose() }
}

if (Test-Path -LiteralPath $appRoot -PathType Container) {
    $resolvedRoot = (Resolve-Path -LiteralPath $appRoot).ProviderPath
    $installDirectory = Get-Item -LiteralPath $resolvedRoot
    $dataDirectory = Get-Item -LiteralPath $root -ErrorAction SilentlyContinue
    if (($installDirectory.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
        ($dataDirectory -and ($dataDirectory.Attributes -band [IO.FileAttributes]::ReparsePoint))) {
        throw 'FontDock registration was removed. The install path points to a linked directory and was left in place.'
    }
    $locked = $false
    foreach ($folder in Get-ChildItem -LiteralPath $resolvedRoot -Directory) {
        if ($folder.Name -notmatch '^[A-F0-9]{64}$' -or
            ($folder.Attributes -band [IO.FileAttributes]::ReparsePoint)) { continue }
        $dll = Join-Path $folder.FullName 'FontDock.dll'
        try {
            if (Test-Path -LiteralPath $dll -PathType Leaf) { Remove-Item -LiteralPath $dll -Force }
            if (!(Get-ChildItem -LiteralPath $folder.FullName -Force)) { Remove-Item -LiteralPath $folder.FullName }
        } catch [IO.IOException] { $locked = $true }
        catch [UnauthorizedAccessException] { $locked = $true }
    }
    if ($locked) {
        Write-Warning 'FontDock is unregistered. Close Word, Excel and PowerPoint and run the uninstaller once more to remove files still in use.'
        return
    }
    $script = Join-Path $resolvedRoot 'Uninstall.ps1'
    if (Test-Path -LiteralPath $script -PathType Leaf) { Remove-Item -LiteralPath $script -Force }
    if (!(Get-ChildItem -LiteralPath $resolvedRoot -Force)) { Remove-Item -LiteralPath $resolvedRoot }
}

foreach ($view in $views) {
    $user = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
    try { $user.DeleteSubKeyTree($uninstallKey, $false) }
    finally { $user.Dispose() }
}
Write-Output "FontDock was removed. Favorites and preferences are kept in $root\Data."
