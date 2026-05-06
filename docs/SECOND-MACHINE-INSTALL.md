# Second-Machine Install

Use this guide when moving a built release candidate from the build machine to a
test workstation or VM.

For pilot sign-off, this guide is not enough by itself. Use
[RELEASE-CHECKLIST.md](RELEASE-CHECKLIST.md) for the full build, package,
install, test, uninstall, reinstall, and rollback gates.

## Files To Copy

Use the freshly built artifacts from `bin\deployment\` on the build machine.

Copy either the self-contained installer artifact set or the standalone
deployment-bundle artifact set. The exact timestamped names are defined in
[PACKAGING-SPEC.md](PACKAGING-SPEC.md) and checked in
[RELEASE-CHECKLIST.md](RELEASE-CHECKLIST.md).

Keep the `.cer` file with the installer set when signing was requested. It is
useful if Windows warns about the local test signing certificate.

Do not send a plain GitHub source checkout to a target machine that lacks
Visual Studio, Windows SDK, or WDK tooling. Generated `bin\` payloads are not
committed to git.

## Before Install

1. Log into Windows as the person who will actually use printRxer, or record the intended `-RuntimeUser`.
2. Make sure Microsoft Outlook is installed and already signed in for that user.
3. Confirm that user has local administrator rights, or that an administrator is available for install.
4. Have the current recipients file ready to copy into `C:\ProgramData\printRxer\data\recipients\`.

## Install

1. If using the installer, run the generated `.exe` as administrator. It leaves the extracted runtime tree under `%ProgramData%\printRxer\installed`.
   To install the printer queue for the preferred shared-workstation posture:

   ```powershell
   .\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe `
     --custom-print-stack `
     --per-user-agent `
     --config-template Production
   ```

   Add `--set-default-printer` only when the test workstation should make
   `printRxer` the default printer.
2. If using the staged bundle, extract it and run this from an elevated PowerShell window:

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
     -UsePrebuiltArtifacts `
     -RegisterScheduledTask `
     -InstallMode CustomPrintStack `
     -ConfigTemplate Production `
     -PerUserInteractiveAgent
   ```

3. Confirm the `printRxer` printer now exists.
4. Copy the current recipient workbook or CSV into `C:\ProgramData\printRxer\data\recipients\`.
5. Print one harmless test page first.
6. Confirm that the foreground picker opens and only offers curated recipient entries.
7. Choose `Send now` for a harmless approved test recipient, then run a separate `Review in Outlook` inspection test and confirm Outlook opens a review item using the correct local Outlook profile.

## What Gets Installed

- A machine-wide printer queue named `printRxer`
- A custom local port monitor named `printrx:`
- A custom XPS driver package
- The managed watcher agent
- A scheduled task named `PrintRxer Agent`
- Working data under `C:\ProgramData\printRxer\`

## Related Guides

- [../DEPLOYMENT.md](../DEPLOYMENT.md)
- [RELEASE-CHECKLIST.md](RELEASE-CHECKLIST.md)
- [PILOT-VALIDATION-MATRIX.md](PILOT-VALIDATION-MATRIX.md)
- [PACKAGING-SPEC.md](PACKAGING-SPEC.md)
- [OPERATIONS-RUNBOOK.md](OPERATIONS-RUNBOOK.md)
- [../SECURITY.md](../SECURITY.md)
- [SUPPORT-LOG-GUIDE.md](SUPPORT-LOG-GUIDE.md)
- [../UNINSTALL.md](../UNINSTALL.md)
