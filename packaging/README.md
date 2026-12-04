# Windows x64 MSI

Build from a Windows-local checkout using the .NET SDK in `global.json`. The build restores WiX SDK and UI extension 7.0.1 via NuGet and explicitly accepts the WiX v7 build-tool EULA. Run the build only if your use is authorized under those terms. The application remains MIT-licensed; the wizard displays the repository `LICENSE` formatted as RTF. The installer is self-contained, per-machine, requires elevation, and defaults to `%ProgramFiles%\M365 Endpoint Inspector`.

```powershell
powershell.exe -NoProfile -NonInteractive -File .\packaging\Test-Package.ps1
powershell.exe -NoProfile -NonInteractive -File .\packaging\Build-Msi.ps1
```

Output: `packaging\output\msi\M365.EndpointInspector.msi`. Use `-OutputRoot` for an alternate dedicated folder; its `publish` and `msi` subdirectories are cleared on each run. Debug symbols are excluded from the MSI. The optional `-ProductVersion` is for building versioned candidates, including upgrade tests.

## Clean Windows VM acceptance

Use a disposable Windows x64 VM without a separately installed .NET Desktop Runtime. Copy the MSI locally and run from an elevated shell:

```powershell
msiexec.exe /i .\M365.EndpointInspector.msi /l*v .\install.log
```

Use full interactive mode (no `/quiet`, `/qn`, `/passive`, `/qb` or `/qr`). On a clean VM, confirm the wizard shows the MIT text including `Wojciech Napierała`, and that Next becomes available after accepting it. Confirm the default folder above, choose a different folder, and verify the installed files are there. Verify Apps & Features shows the expected version. Launch from Start, open the bundled demo without network access, and verify the license and notices in the installed directory. For major-upgrade testing, install a higher version (for example `1.0.2`) over an older candidate, confirm one Apps & Features entry, and verify attempting to install the older MSI is rejected. Uninstall the currently installed version from Apps & Features (or use `msiexec.exe /x <installed-version.msi> /l*v .\uninstall.log`), then confirm the application files and Start shortcut are removed. Do not run these steps on the build host.
