# RAPID repository instructions

## Keep the public RAPID website current

- Update [the RAPID website](https://duserzym.github.io/RAPID/) when code reaches a public or operator-facing milestone. Examples include a new app or diagnostic, an important workflow change, newly supported hardware, a change in migration readiness, or a release that changes how users install or run RAPID.
- Edit the deployed source under `docs/site/` in the same change as the milestone. If the code is already merged, make a follow-up website commit. Update the affected app page in `docs/site/apps/index.html` and the homepage in `docs/site/index.html` when it introduces an app or changes a public project milestone.
- Describe what users can do, how to launch it, and any relevant hardware or installation requirements. Cite the source, documentation, or public release. Label bench, pilot, and released capabilities according to verified status. Use current screenshots only when they help explain the change.
- Check the affected page routes, links, and assets before pushing. The existing [Pages workflow](.github/workflows/pages.yml) deploys changes to `docs/site/` from `main`. After publication, verify the updated page at the public URL and record that URL in the milestone handoff.
- Keep routine refactors and internal-only fixes in the code history unless they change operator instructions or public status.

## Install compiled apps on the station after every build

- Whenever a RapidPy app is compiled (any `RapidPy/*/build_windows.bat` or PyInstaller spec under `installer/`), run the installer step `tools/install_windows_apps.ps1` for the apps that were built, in the same session. The station operator must never have to look for a new build.
- The installer copies each built executable to a fixed per-user location (`%LOCALAPPDATA%\Programs\RapidPy\<App>\`), so shortcuts and taskbar pins stay valid across rebuilds; registers each app in the Start menu (`RapidPy` folder) and in Installed apps; creates or updates its desktop shortcut; and keeps its taskbar pin, setting the app's AppUserModelID on every shortcut so the running window groups under the pin.
- Never stop a running RapidPy app to replace its executable: it may be driving hardware. If the target is in use, stage the new build next to it and report that the app must be closed to finish the update.
- Agents running inside the Claude desktop app run the installer through the app's terminal (`run_in_terminal`), not the sandboxed shell, so the Start menu, desktop and `%LOCALAPPDATA%` changes are visible to Windows.
