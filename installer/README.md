# Install compiled RapidPy apps on Windows

From a RAPID checkout, use Windows PowerShell 5.1 as the station user. To install
all existing RapidPy builds in `dist`, run the installer.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\install_windows_apps.ps1
```

The installer puts app files under `%LOCALAPPDATA%\Programs\RapidPy\<app>`.
Open an app from **Start > All apps > RapidPy** or its desktop shortcut. Windows
also lists each app under **Settings > Apps > Installed apps**. Keep the checkout
at the same path for the Installed apps uninstall command.

```powershell
# Preview all actions without changing files, shortcuts, or registry values
.\tools\install_windows_apps.ps1 -WhatIf

# Install specific apps without creating or updating desktop links
.\tools\install_windows_apps.ps1 -App af_tuner,gaussmeter_control -NoDesktop

# Install from an alternate output directory or to a custom per-user directory
.\tools\install_windows_apps.ps1 -DistDir D:\RapidPyBuilds -InstallRoot D:\RapidPyApps

# Remove selected apps or omit -App to remove all apps at this install root
.\tools\install_windows_apps.ps1 -Uninstall -App af_tuner
```

An app selector accepts the source directory name or executable stem, such as
`RapidPyAFTuner`. The app names and shortcut AUMIDs are listed in
[`tools/windows_apps.psd1`](../tools/windows_apps.psd1). Close an app when its
operator can safely do so, then rerun the installer to apply its staged update.
One-file builds stage as `<exe>.new` beside the running executable. The portable
RAPID Main layout stages the complete app in a sibling `<app>.new` directory
so the executables and `_internal` runtime move together. Keep operator files
outside the portable app folder so it can be replaced as a unit.

RAPID Main includes `RapidPyMainConsole.exe` for command-line diagnostics. The
installer keeps it with Main and registers it in App Paths. USB-234 Output Test
installs separately from its standalone build or from the same portable bundle.
You can point `-DistDir` at the extracted portable bundle. Installing the FW Bell
driver utility makes it available in Start. Driver installation remains a separate
administrator action, and instruments still require their documented drivers.

## Build and install

Set up Python 3.11 or newer and install the package and build dependencies into
the interpreter you intend to use.

```powershell
python -m pip install 'setuptools>=69' wheel './RapidPy[build]'
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\build_and_install_all.ps1
```

The build script uses `.venv\Scripts\python.exe` if present, then Python on
`PATH`. Override it with `-Python` when needed. Every individual
`RapidPy\<app>\build_windows.bat` installs its app after compilation. Set
`RAPIDPY_SKIP_INSTALL=1` for an individual build used to produce artifacts
only. For a direct standalone PyInstaller build, set `RAPIDPY_STANDALONE_APP`
to a target in [`rapid_standalone.spec`](rapid_standalone.spec), then install
that app with `-App` after compilation.

## Optional Windows 11 taskbar policy

Add `-PinTaskbar` to install using the Windows 11 Start Layout policy. The
installer writes an append-only `LayoutModification.xml` with the Start menu
links and sets `StartLayoutFile` and `LockedStartLayout` in
`HKCU\Software\Policies\Microsoft\Windows\Explorer`. Append preserves existing
personal and default pins. The installer saves the original values and types
before the first change. `-Uninstall -PinTaskbar` restores both values for the
user, including values that were originally absent. Domain or MDM policy may
override the local settings. [Microsoft policy mapping](https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-start#startlayout),
[Microsoft taskbar XML schema](https://learn.microsoft.com/en-us/windows/configuration/taskbar/xsd).

Microsoft documents that the taskbar-only Start Layout GPO locks the default
Start layout. Users can still rearrange, add, or remove taskbar pins unless
another policy restricts them. The GPO applies at the next sign-in and checks the
XML timestamp on each sign-in, applying a newer layout. A policy refresh can
restore removed policy pins. Windows 11 24H2 with KB5060829 and later supports
`PinGeneration` to honor user removals. This installer uses the default
repinning behavior. Newer Windows builds can also apply pins during policy
refresh without restarting Explorer. [Microsoft taskbar pin guidance](https://learn.microsoft.com/en-us/windows/configuration/taskbar/pinned-apps),
[Microsoft release preview notes](https://blogs.windows.com/windows-insider/2025/09/12/releasing-windows-11-builds-26100-6713-and-26200-6713-to-the-release-preview-channel/).
