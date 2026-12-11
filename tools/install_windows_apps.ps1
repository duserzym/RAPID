#Requires -Version 5.1
<#
.SYNOPSIS
    Installs or removes compiled RapidPy apps for the current Windows user.
.DESCRIPTION
    Installs known builds from dist, including the RAPID Main portable bundle.
    A busy executable is staged and picked up on the next installer run.

    -PinTaskbar opts into the Windows 11 Start Layout policy. It appends
    installed Start menu links, preserves existing personal and default pins,
    and backs up StartLayoutFile and LockedStartLayout under HKCU.
    Microsoft documents that a taskbar-only Start Layout GPO locks the
    default Start layout. Users can still manage their taskbar pins unless
    another policy prevents it. The GPO applies at sign-in and checks the
    XML timestamp at each sign-in. Policy refresh can restore removed
    policy pins. Newer Windows builds can apply pins during policy refresh
    without restarting Explorer. Windows 11 24H2 with KB5060829 supports
    PinGeneration to honor user removals. This installer uses the default
    repinning behavior.
    See https://learn.microsoft.com/en-us/windows/configuration/taskbar/pinned-apps

    -Uninstall -PinTaskbar restores the two original policy values for this
    user, independently of which apps are being removed.
.PARAMETER App
    App directory names or executable stems. Defaults to the known apps
    with a build or staged update. For uninstall it defaults to installed apps.
.PARAMETER DistDir
    Build output directory. Defaults to dist in the repository.
.PARAMETER InstallRoot
    Parent directory of the installed apps. Defaults to LOCALAPPDATA\Programs\RapidPy.
.PARAMETER NoDesktop
    Skip creating or updating desktop shortcuts. Uninstall removes them.
.PARAMETER PinTaskbar
    Opt into the taskbar XML policy or restore its backup during uninstall.
.PARAMETER Uninstall
    Remove the selected apps, staged updates, shortcuts and registrations.
.PARAMETER WhatIf
    Show filesystem, shortcut and registry actions without making changes.
.EXAMPLE
    .\tools\install_windows_apps.ps1 -App af_tuner,rapid_main -WhatIf
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string[]]$App,
    [string]$DistDir,
    [string]$InstallRoot,
    [switch]$NoDesktop,
    [switch]$PinTaskbar,
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'
$apps = Import-PowerShellDataFile (Join-Path $PSScriptRoot 'windows_apps.psd1')
$repoRoot = Split-Path -Parent $PSScriptRoot
if (-not $DistDir) { $DistDir = Join-Path $repoRoot 'dist' }
if (-not $InstallRoot) { $InstallRoot = Join-Path $env:LOCALAPPDATA 'Programs\RapidPy' }
$DistDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($DistDir)
$InstallRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($InstallRoot)
$startMenu = Join-Path ([Environment]::GetFolderPath('Programs', 'DoNotVerify')) 'RapidPy'
$desktop = [Environment]::GetFolderPath('DesktopDirectory', 'DoNotVerify')
$uninstallRoot = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall'
$appPathsRoot = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths'
$policyKey = 'Software\Policies\Microsoft\Windows\Explorer'
$policyNames = @('StartLayoutFile', 'LockedStartLayout')
$policyFolder = Join-Path $env:LOCALAPPDATA 'Programs\RapidPy'
$layoutPath = Join-Path $policyFolder 'LayoutModification.xml'
$backupPath = Join-Path $policyFolder 'StartLayoutPolicyBackup.clixml'

function Initialize-NativeSupport {
    if ('RapidPy.WindowsInstall' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace RapidPy {
    public static class WindowsInstall {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool MoveFileEx(string source, string target, int flags);

        public static void ReplaceFile(string source, string target) {
            // Same-volume rename, with replacement and write-through.
            if (!MoveFileEx(source, target, 0x1 | 0x8))
                throw new Win32Exception(Marshal.GetLastWin32Error());
        }

        [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
        private class ShellLink {}

        [StructLayout(LayoutKind.Sequential)]
        private struct PropertyKey {
            public Guid Format;
            public uint Id;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct CountedPointer {
            public uint Count;
            public IntPtr Pointer;
        }

        [StructLayout(LayoutKind.Explicit)]
        private struct PropVariant {
            [FieldOffset(0)] public ushort Type;
            [FieldOffset(8)] public IntPtr String;
            // Give the native union its full size on both 32- and 64-bit Windows.
            [FieldOffset(8)] private CountedPointer vector;
        }

        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"),
         InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IPropertyStore {
            void GetCount(out uint count);
            void GetAt(uint index, out PropertyKey key);
            void GetValue(ref PropertyKey key, out PropVariant value);
            void SetValue(ref PropertyKey key, ref PropVariant value);
            void Commit();
        }

        public static void SetShortcutAppId(string path, string appId) {
            object link = new ShellLink();
            PropVariant value = new PropVariant {
                Type = 31, // VT_LPWSTR
                String = Marshal.StringToCoTaskMemUni(appId)
            };
            try {
                var file = (IPersistFile)link;
                file.Load(path, 2); // STGM_READWRITE
                var store = (IPropertyStore)link;
                PropertyKey key = new PropertyKey {
                    Format = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"),
                    Id = 5 // PKEY_AppUserModel_ID
                };
                store.SetValue(ref key, ref value);
                store.Commit();
                file.Save(path, true);
            } finally {
                Marshal.FreeCoTaskMem(value.String);
                Marshal.FinalReleaseComObject(link);
            }
        }
    }
}
'@
}

function Test-BusyExecutable($Path) {
    $name = [IO.Path]::GetFileNameWithoutExtension($Path)
    foreach ($process in Get-Process -Name $name -ErrorAction SilentlyContinue) {
        # A matching elevated process may hide its path from this user.
        if (-not $process.Path -or $process.Path -eq $Path) { return $true }
    }
    if ([IO.File]::Exists($Path)) {
        try {
            # MoveFileEx can report access denied for a file held without delete sharing.
            $probe = [IO.File]::Open($Path, 'Open', 'Read', 'None')
            $probe.Dispose()
        } catch {
            if (Test-FileLockError $_) { return $true }
        }
    }
    return $false
}

function Test-FileLockError($Failure) {
    $exception = $Failure.Exception.GetBaseException()
    if ($exception -is [ComponentModel.Win32Exception]) { return $exception.NativeErrorCode -in @(32, 33, 1224) }
    return ($exception.HResult -band 0xffff) -in @(32, 33, 1224)
}

function Remove-BundleDirectory($Path) {
    # Only the generated staging and backup siblings below may be removed recursively.
    if ([IO.Path]::GetDirectoryName($Path).TrimEnd('\') -ne $InstallRoot.TrimEnd('\') -or
        [IO.Path]::GetFileName($Path) -notmatch '\.(old|new|[0-9a-f]{32}\.tmp)$') {
        throw "Refusing to remove unexpected bundle directory $Path"
    }
    if ([IO.Directory]::Exists($Path)) { [IO.Directory]::Delete($Path, $true) }
}

function New-AppShortcut($Path, $Target, $Metadata) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
    $temporary = Join-Path ([IO.Path]::GetDirectoryName($Path)) ([guid]::NewGuid().ToString('N') + '.lnk')
    $link = $shell.CreateShortcut($temporary)
    try {
        $link.TargetPath = $Target
        $link.WorkingDirectory = [IO.Path]::GetDirectoryName($Target)
        $link.IconLocation = "$Target,0"
        $link.Description = $Metadata.Name
        $link.Save()
        [RapidPy.WindowsInstall]::SetShortcutAppId($temporary, $Metadata.Aumid)
        [RapidPy.WindowsInstall]::ReplaceFile($temporary, $Path)
    } finally {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($link)
        [IO.File]::Delete($temporary)
    }
}

function Set-AppRegistration($Key, $AppName, $Location, $Metadata, $Version, $Executables) {
    # Escape a trailing backslash when the caller supplies a drive root.
    $commandRoot = $InstallRoot -replace '(\\+)$', '$1$1'
    $uninstallCommand = '"{0}" -NoProfile -ExecutionPolicy Bypass -File "{1}" -Uninstall -App "{2}" -InstallRoot "{3}"' -f
        (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'), $PSCommandPath, $AppName, $commandRoot
    $properties = @{
        DisplayName = $Metadata.Name
        DisplayIcon = (Join-Path $Location ($Metadata.Exe + '.exe')) + ',0'
        DisplayVersion = $Version
        Publisher = 'Institute for Rock Magnetism'
        InstallLocation = $Location
        UninstallString = $uninstallCommand
    }
    $registration = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($Key.Substring('HKCU:\'.Length))
    try {
        foreach ($property in $properties.GetEnumerator()) {
            $registration.SetValue($property.Key, $property.Value)
        }
    } finally {
        $registration.Dispose()
    }
    foreach ($exeName in $Executables) {
        $path = Join-Path $appPathsRoot $exeName
        $registration = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($path.Substring('HKCU:\'.Length))
        try {
            $registration.SetValue('', (Join-Path $Location $exeName))
            $registration.SetValue('Path', $Location)
        } finally {
            $registration.Dispose()
        }
    }
}

function Update-TaskbarPolicy($Links) {
    [void][IO.Directory]::CreateDirectory($policyFolder)
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($policyKey)
    try {
        if (-not [IO.File]::Exists($backupPath)) {
            $values = @(foreach ($name in $policyNames) {
                if ($key.GetValueNames() -contains $name) {
                    @{
                        Name = $name
                        Kind = $key.GetValueKind($name).ToString()
                        Value = $key.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                    }
                }
            })
            $temporary = $backupPath + '.tmp'
            Export-Clixml -LiteralPath $temporary -InputObject @($values)
            [RapidPy.WindowsInstall]::ReplaceFile($temporary, $backupPath)
        }

        $layoutNs = 'http://schemas.microsoft.com/Start/2014/LayoutModification'
        $defaultNs = 'http://schemas.microsoft.com/Start/2014/FullDefaultLayout'
        $taskbarNs = 'http://schemas.microsoft.com/Start/2014/TaskbarLayout'
        if ([IO.File]::Exists($layoutPath)) {
            $previous = [xml][IO.File]::ReadAllText($layoutPath)
            $Links = @($Links) + @(
                foreach ($pin in $previous.GetElementsByTagName('DesktopApp', $taskbarNs)) {
                    $linkPath = $pin.GetAttribute('DesktopApplicationLinkPath')
                    if ([IO.File]::Exists($linkPath)) { $linkPath }
                }
            )
        }
        $layout = New-Object System.Xml.XmlDocument
        $root = $layout.AppendChild($layout.CreateElement('LayoutModificationTemplate', $layoutNs))
        $root.SetAttribute('Version', '1')
        $collection = $root.AppendChild($layout.CreateElement('CustomTaskbarLayoutCollection', $layoutNs))
        $collection.SetAttribute('PinListPlacement', 'Append')
        $taskbar = $collection.AppendChild($layout.CreateElement('defaultlayout', 'TaskbarLayout', $defaultNs))
        $pinList = $taskbar.AppendChild($layout.CreateElement('taskbar', 'TaskbarPinList', $taskbarNs))
        foreach ($linkPath in $Links | Sort-Object -Unique) {
            $pin = $pinList.AppendChild($layout.CreateElement('taskbar', 'DesktopApp', $taskbarNs))
            $pin.SetAttribute('DesktopApplicationLinkPath', $linkPath)
        }
        if (-not [IO.File]::Exists($layoutPath) -or [IO.File]::ReadAllText($layoutPath) -cne $layout.OuterXml) {
            [IO.File]::WriteAllText($layoutPath + '.tmp', $layout.OuterXml)
            [RapidPy.WindowsInstall]::ReplaceFile($layoutPath + '.tmp', $layoutPath)
        }
        $key.SetValue('StartLayoutFile', $layoutPath, [Microsoft.Win32.RegistryValueKind]::String)
        $key.SetValue('LockedStartLayout', 1, [Microsoft.Win32.RegistryValueKind]::DWord)
    } finally {
        $key.Dispose()
    }
}

function Restore-TaskbarPolicy {
    if (-not [IO.File]::Exists($backupPath)) { return }
    $backup = Import-Clixml -LiteralPath $backupPath
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($policyKey)
    try {
        foreach ($name in $policyNames) {
            $saved = $backup | Where-Object { $_.Name -eq $name }
            if ($saved) {
                $value = $saved.Value
                if ($saved.Kind -eq 'MultiString') { $value = [string[]]$value }
                if ($saved.Kind -in @('Binary', 'None')) { $value = [byte[]]$value }
                $key.SetValue($name, $value, [Microsoft.Win32.RegistryValueKind]$saved.Kind)
            } else {
                $key.DeleteValue($name, $false)
            }
        }
    } finally {
        $key.Dispose()
    }
    [IO.File]::Delete($layoutPath)
    [IO.File]::Delete($backupPath)
}

function Install-OneFile($Source, $Target) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Target))
    $pending = $Target + '.new'
    if ($Source -and (-not [IO.File]::Exists($pending) -or
        [IO.File]::GetLastWriteTimeUtc($Source) -ge [IO.File]::GetLastWriteTimeUtc($pending))) {
        $temporary = $pending + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
        try {
            [IO.File]::Copy($Source, $temporary)
            [RapidPy.WindowsInstall]::ReplaceFile($temporary, $pending)
        } finally {
            [IO.File]::Delete($temporary)
        }
    }
    if (Test-BusyExecutable $Target) { return $false }
    try {
        [RapidPy.WindowsInstall]::ReplaceFile($pending, $Target)
    } catch {
        if ((Test-FileLockError $_) -or (Test-BusyExecutable $Target)) { return $false }
        throw
    }
    return $true
}

function Install-PortableBundle($SourceDir, $Location, $ExeNames, $PayloadFiles) {
    $pending = $Location + '.new'
    $backup = $Location + '.old'
    if ([IO.Directory]::Exists($backup)) {
        if (-not [IO.Directory]::Exists($Location)) { [IO.Directory]::Move($backup, $Location) }
        else { Remove-BundleDirectory $backup }
    }
    if ($SourceDir -and (-not [IO.Directory]::Exists($pending) -or
        [IO.File]::GetLastWriteTimeUtc((Join-Path $SourceDir $ExeNames[0])) -ge
        [IO.File]::GetLastWriteTimeUtc((Join-Path $pending $ExeNames[0])))) {
        $temporary = $Location + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
        try {
            [void][IO.Directory]::CreateDirectory($temporary)
            foreach ($name in $ExeNames + $PayloadFiles + @('_internal')) {
                $item = Join-Path $SourceDir $name
                if (Test-Path -LiteralPath $item) {
                    Copy-Item -LiteralPath $item -Destination $temporary -Recurse
                }
            }
            Remove-BundleDirectory $pending
            [IO.Directory]::Move($temporary, $pending)
        } finally {
            Remove-BundleDirectory $temporary
        }
    }
    # The staged bundle supersedes an earlier standalone USB-234 update.
    $standaloneUpdate = (Join-Path $Location $ExeNames[0]) + '.new'
    if ([IO.File]::Exists($standaloneUpdate)) { [IO.File]::Delete($standaloneUpdate) }
    foreach ($name in $ExeNames) {
        if (Test-BusyExecutable (Join-Path $Location $name)) { return $false }
    }
    if ([IO.Directory]::Exists($Location)) {
        $managed = $ExeNames + $PayloadFiles + @('_internal')
        $other = Get-ChildItem -LiteralPath $Location -Force | Where-Object { $_.Name -notin $managed }
        if ($other) { throw "Move files outside the portable bundle before updating: $($other.FullName -join ', ')" }
        try {
            [IO.Directory]::Move($Location, $backup)
        } catch {
            if ((Test-FileLockError $_) -or
                ($ExeNames | Where-Object { Test-BusyExecutable (Join-Path $Location $_) })) { return $false }
            throw
        }
    }
    try {
        [IO.Directory]::Move($pending, $Location)
    } catch {
        if ([IO.Directory]::Exists($backup)) { [IO.Directory]::Move($backup, $Location) }
        throw
    }
    Remove-BundleDirectory $backup
    return $true
}

$requested = if ($App) {
    foreach ($selector in ($App -split ',')) {
        $name = $selector.Trim()
        if ($apps.ContainsKey($name)) { $name.ToLowerInvariant(); continue }
        $match = $apps.Keys | Where-Object {
            $apps[$_].Exe -eq $name -or $apps[$_].Console -eq $name
        }
        if (-not $match) { throw "Unknown RapidPy app '$name'. Choose from: $($apps.Keys -join ', ')" }
        $match
    }
} else {
    $apps.Keys
}

$project = Join-Path $repoRoot 'RapidPy\pyproject.toml'
if (-not $Uninstall) {
    $versionMatch = [regex]::Match([IO.File]::ReadAllText($project), '(?m)^version\s*=\s*"([^"]+)"')
    if (-not $versionMatch.Success) { throw "Could not read the RapidPy package version from $project" }
    $version = $versionMatch.Groups[1].Value
}

$mutex = $null
$ownsMutex = $false
$shell = $null
$pins = @()
$errors = @()
try {
    if (-not $WhatIfPreference) {
        $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $mutex = [Threading.Mutex]::new($false, "Local\RapidPy.WindowsInstall.$sid")
        try {
            $ownsMutex = $mutex.WaitOne([TimeSpan]::FromSeconds(30))
            if (-not $ownsMutex) { throw 'Another RapidPy installer is running.' }
        } catch [Threading.AbandonedMutexException] {
            $ownsMutex = $true
        }
        Initialize-NativeSupport
    }
    foreach ($appName in $requested | Sort-Object -Unique) {
        try {
            $metadata = $apps[$appName]
            $location = Join-Path $InstallRoot $appName
            $exe = $metadata.Exe + '.exe'
            $target = Join-Path $location $exe
            $entry = Join-Path $uninstallRoot "RapidPy.$appName"
            $linkName = if ($metadata.Link) { $metadata.Link } else { $metadata.Name }
            $startLink = Join-Path $startMenu ($linkName + '.lnk')
            $desktopLink = Join-Path $desktop ($linkName + '.lnk')
            $exeNames = @($exe)
            $appPathNames = @($exe)
            $payloadFiles = @()
            if ($metadata.Console) {
                $appPathNames += $metadata.Console + '.exe'
                $exeNames = $appPathNames + @('RapidPyUSB234Test.exe')
                $payloadFiles = @('OperatorGuide.md', 'StationAcceptance.md', 'Verify-RapidPy.ps1',
                                  'portable_bundle.psm1', 'build_manifest.json')
            }

            if ($Uninstall) {
                if (-not $App -and -not (Test-Path -LiteralPath $location) -and
                    -not (Test-Path -LiteralPath ($location + '.new')) -and
                    -not (Test-Path -LiteralPath ($location + '.old')) -and
                    -not (Test-Path -LiteralPath $entry)) { continue }
                if ($PSCmdlet.ShouldProcess($location, "Remove app files, staged updates, '$startLink', '$desktopLink', '$entry' and App Paths for $($appPathNames -join ', ')")) {
                    if (Test-Path -LiteralPath $entry) {
                        $registered = (Get-ItemProperty -LiteralPath $entry).InstallLocation
                        if ($registered -and $registered -ne $location) {
                            throw "$appName is registered at '$registered'. Use its install root to uninstall it."
                        }
                    }
                    foreach ($name in $exeNames) {
                        $path = Join-Path $location $name
                        if (Test-BusyExecutable $path) { throw "Close $appName to uninstall it." }
                    }
                    foreach ($name in $exeNames + $payloadFiles + @($exe + '.new')) {
                        $path = Join-Path $location $name
                        if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
                    }
                    if ($metadata.Bundle) {
                        $runtime = Join-Path $location '_internal'
                        if ([IO.Directory]::Exists($runtime)) {
                            # Use a verified sibling for recursive cleanup.
                            Remove-BundleDirectory ($location + '.old')
                            [IO.Directory]::Move($runtime, ($location + '.old'))
                        }
                        Remove-BundleDirectory ($location + '.old')
                        Remove-BundleDirectory ($location + '.new')
                    }
                    foreach ($path in @($startLink, $desktopLink)) {
                        if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
                    }
                    foreach ($key in @($entry) + @($appPathNames | ForEach-Object { Join-Path $appPathsRoot $_ })) {
                        if (Test-Path -LiteralPath $key) { Remove-Item -LiteralPath $key }
                    }
                    if ([IO.Directory]::Exists($location) -and -not (Get-ChildItem -LiteralPath $location -Force)) {
                        [IO.Directory]::Delete($location)
                    }
                }
                continue
            }

            $source = Join-Path $DistDir $exe
            $bundle = $null
            if ($metadata.Bundle -and [IO.File]::Exists($source) -and
                [IO.Directory]::Exists((Join-Path $DistDir '_internal'))) {
                $bundle = $DistDir
            } elseif ($metadata.Bundle -and ($metadata.Console -or (-not [IO.File]::Exists($source) -and
                -not [IO.File]::Exists($target + '.new')))) {
                $candidate = Join-Path $DistDir $metadata.Bundle
                if ([IO.File]::Exists((Join-Path $candidate $exe))) { $bundle = $candidate }
            }
            $standalone = -not $metadata.Console -and -not $bundle -and [IO.File]::Exists($source)
            $portable = $bundle -or (-not $standalone -and [IO.Directory]::Exists($location + '.new'))
            if ($bundle) {
                foreach ($name in $exeNames) {
                    if (-not [IO.File]::Exists((Join-Path $bundle $name))) { throw "Missing $name in portable bundle $bundle." }
                }
                if (-not [IO.Directory]::Exists((Join-Path $bundle '_internal'))) { throw "Missing _internal in portable bundle $bundle." }
            }
            if (-not $portable -and ($metadata.Console -or -not [IO.File]::Exists($source)) -and
                -not [IO.File]::Exists($target + '.new')) {
                if ($App) { throw "No build or staged update for $appName in $DistDir or $location." }
                continue
            }
            $stage = $target + '.new'
            $build = $source
            if ($portable) {
                $stage = $location + '.new'
                $build = $bundle
            }
            $copyAction = "Apply staged update from '$stage' if the app is closed"
            if ($build -and (Test-Path -LiteralPath $build)) {
                $copyAction = "Copy '$build' to a temporary path, stage at '$stage', and promote when closed"
            }
            $ready = $false
            if ($PSCmdlet.ShouldProcess($target, $copyAction)) {
                if ($portable) {
                    $ready = Install-PortableBundle $bundle $location $exeNames $payloadFiles
                } else {
                    if (-not [IO.File]::Exists($source)) { $source = $null }
                    $ready = Install-OneFile $source $target
                    if ($metadata.Bundle -and $standalone) { Remove-BundleDirectory ($location + '.new') }
                }
                if (-not $ready) { Write-Warning "close $appName to finish the update, then rerun this installer." }
            }
            if ($WhatIfPreference -or $ready) {
                foreach ($link in @($startLink) + @($desktopLink | Where-Object { -not $NoDesktop })) {
                    if ($PSCmdlet.ShouldProcess($link, "Create or update shortcut to '$target' with AUMID '$($metadata.Aumid)'")) {
                        if (-not $shell) { $shell = New-Object -ComObject WScript.Shell }
                        New-AppShortcut $link $target $metadata
                    }
                }
                if ($PSCmdlet.ShouldProcess($entry, "Register Installed apps (version $version) and App Paths under '$appPathsRoot' for $($appPathNames -join ', ')")) {
                    Set-AppRegistration $entry $appName $location $metadata $version $appPathNames
                }
            }
            if ($WhatIfPreference -or [IO.File]::Exists($startLink)) { $pins += $startLink }
        } catch {
            $errors += "$($appName): $($_.Exception.Message)"
        }
    }
    if ($PinTaskbar) {
        if ($Uninstall) {
            if ($PSCmdlet.ShouldProcess("HKCU:\$policyKey", "Restore both policy values from '$backupPath' and remove '$layoutPath'")) {
                Restore-TaskbarPolicy
            }
        } elseif ($pins.Count -and $PSCmdlet.ShouldProcess("HKCU:\$policyKey",
            "Back up StartLayoutFile and LockedStartLayout to '$backupPath', write append layout '$layoutPath', and set both policy values")) {
            Update-TaskbarPolicy $pins
        }
    }
    if ($errors.Count) { throw ($errors -join [Environment]::NewLine) }
} finally {
    if ($shell) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($shell) }
    if ($ownsMutex) { $mutex.ReleaseMutex() }
    if ($mutex) { $mutex.Dispose() }
}
