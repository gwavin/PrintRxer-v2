# Quick Install Checklist

This is the shortest install entry point. For a partner-facing pilot candidate,
use [docs/RELEASE-CHECKLIST.md](docs/RELEASE-CHECKLIST.md) instead; it includes
build, signing, packaging, uninstall, reinstall, and rollback gates.

## Before You Start

You need:

1. Windows 10 or 11
2. local administrator rights
3. Microsoft Outlook installed and already signed in
4. the current recipient workbook or CSV ready to copy
5. a packaged installer or staged deployment bundle from the build machine

Do not start from a plain source-only GitHub checkout on a target machine that
lacks Visual Studio, Windows SDK, or WDK tooling. Generated installer and `bin\`
payloads are not committed to git.

## Build-Machine Output

Use a release candidate built by the packaging commands in
[DEPLOYMENT.md](DEPLOYMENT.md). The standard artifact names are governed by
[docs/PACKAGING-SPEC.md](docs/PACKAGING-SPEC.md) and checked in
[docs/RELEASE-CHECKLIST.md](docs/RELEASE-CHECKLIST.md).

For a quick install, the target machine only needs one of these artifact sets:

- the self-contained installer `.exe` plus its generated note, manifest,
  checksums, and `.cer` file when signed
- or the standalone deployment bundle `.zip` plus its generated manifest and
  checksums

## Target-Machine Install

1. Copy the installer artifacts or extracted deployment bundle to the target machine.
2. Run the installer `.exe` as administrator.
3. If using the staged bundle, run this from an elevated PowerShell window inside the extracted bundle:

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 -UsePrebuiltArtifacts
   ```

4. Copy the current recipient workbook or CSV into:

   `C:\ProgramData\printRxer\data\recipients\`

5. Print one harmless test page before using live prescriptions.

## What Success Looks Like

Confirm:

1. a printer named `printRxer` exists
2. the scheduled task `PrintRxer Agent` exists and runs
3. the recipient file is present under `C:\ProgramData\printRxer\data\recipients\`
4. the foreground picker opens before Outlook
5. Outlook opens only after a curated-list recipient is selected

For full pilot sign-off, continue with [docs/RELEASE-CHECKLIST.md](docs/RELEASE-CHECKLIST.md).
