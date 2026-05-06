# Packaging Spec

## Purpose

This is the concise packaging and deployment reference for a desktop engineering
or endpoint management reviewer.

It describes the current pilot packaging footprint. It does not introduce new
runtime behaviour.

## Release Artifacts

Build-machine release artifacts use timestamped names:

- installer: `printRxer-installer-<yyyyMMdd-HHmmss>.exe`
- embedded installer bundle: `printRxer-installer-<yyyyMMdd-HHmmss>-bundle.zip`
- standalone deployment bundle: `printRxer-deployment-bundle-<yyyyMMdd-HHmmss>.zip`
- manifest: `<artifact-base>-manifest.json`
- checksums: `<artifact-base>-SHA256SUMS.txt`
- installer note: `<installer-base>-INSTALL-ME-FIRST.txt`
- signing certificate export, when signed: `<installer-base>.cer`

User-facing pilot installers may use a clearer filename such as
`MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe`. This does not
rename the internal queue, task, driver, port, or config identifiers.

Clean pilot packages should be built with live workstation config and live
recipient data excluded.

## What Gets Installed

Default agent-only install:

- scheduled task: `PrintRxer Agent`, when `-RegisterScheduledTask` is used
- managed agent executable: `bin\PrintRxer.Agent.exe` under the retained install tree
- install scripts and package payloads under the retained install tree
- local working data under `%ProgramData%\printRxer`

Optional custom print stack components, installed only with `-InstallMode CustomPrintStack`:

- printer queue: `printRxer`
- printer port: `printrx:`
- port monitor: `PrintRxer Port Monitor`
- port monitor DLL: `C:\Windows\System32\PrintRxerPortMonitor.dll`
- printer driver: `PrintRxer XPS Driver`

The active mail handoff remains local Outlook COM. The package does not install
a backend service, SMTP sender, Microsoft Graph sender, or relay component.

## Where It Gets Installed

The application root should be resolved from the scheduled task working
directory. It contains `bin\`, `config\`, `tools\`, and related package files.

For the self-contained installer path, the installer extracts and retains a
runtime tree under:

`%ProgramData%\printRxer\installed\stage-<random>`

The scheduled task points at that retained tree:

```powershell
Get-ScheduledTask -TaskName 'PrintRxer Agent' |
  Select-Object -ExpandProperty Actions |
  Format-List Execute,Arguments
```

The default working root is:

`%ProgramData%\printRxer`

Important subfolders:

- `%ProgramData%\printRxer\work\spool`
- `%ProgramData%\printRxer\work\incoming`
- `%ProgramData%\printRxer\work\processing`
- `%ProgramData%\printRxer\work\archive\drafts`
- `%ProgramData%\printRxer\work\archive\sent`
- `%ProgramData%\printRxer\work\archive\unmatched`
- `%ProgramData%\printRxer\work\archive\failed`
- `%ProgramData%\printRxer\work\logs`
- `%ProgramData%\printRxer\data\recipients`

For a standalone deployment bundle or source/script install, the app root is
wherever the bundle is extracted and installed from. In those modes,
`%ProgramData%\printRxer\installed` may not exist. Record the actual app root
from the scheduled task rather than assuming the self-contained installer path.

The working root remains `%ProgramData%\printRxer` unless the config is changed.

## Machine-Wide Changes

The default install requires local administrator rights and changes:

- scheduled task registration for the configured runtime user
- ACLs under `%ProgramData%\printRxer`

The custom print stack mode additionally changes:

- Windows print monitor registration under `HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\PrintRxer Port Monitor`
- system DLL placement under `C:\Windows\System32`
- printer driver registration
- printer queue and port registration

The scheduled task uses:

- task name: `PrintRxer Agent`
- principal: configured runtime user, or `BUILTIN\Users` when
  `-PerUserInteractiveAgent` is used
- logon type: interactive
- run level: limited
- triggers: user logon plus a repeating availability trigger
- command: `PrintRxer.Agent.exe watch --config "<install-root>\config\printrxer.settings.json"`

The configured runtime user needs an interactive Outlook profile.

## Shared Workstations

Use `-PerUserInteractiveAgent` for shared clinical workstations. It registers an
all-users interactive logon task and enables `Processing.RequireJobOwnerMatch`.
The custom print stack records the submitting user in `metadata.json`, and each
agent processes only matching jobs.

Do not replace this with a machine service driving Outlook across sessions.

## Install Commands

Self-contained installer path:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe
```

Run as administrator or approve UAC. With no options, the self-contained
installer defaults to agent-only mode and does not create the printer queue.
To install the printer queue for the current shared-workstation posture, use:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe `
  --custom-print-stack `
  --per-user-agent `
  --config-template Production
```

Add `--set-default-printer` only when the pilot machine has explicitly approved
the default-printer change.

Standalone deployment bundle path:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
  -UsePrebuiltArtifacts `
  -RegisterScheduledTask `
  -ConfigTemplate Production
```

Custom print stack install after approval:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
  -UsePrebuiltArtifacts `
  -RegisterScheduledTask `
  -InstallMode CustomPrintStack `
  -ConfigTemplate Production
```

Add `-SetAsDefault` only when the pilot machine has explicitly approved the default-printer change.

If an administrator installs for another user:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
  -UsePrebuiltArtifacts `
  -RegisterScheduledTask `
  -ConfigTemplate Production `
  -RuntimeUser 'DOMAIN\UserName'
```

For a shared workstation:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
  -UsePrebuiltArtifacts `
  -RegisterScheduledTask `
  -PerUserInteractiveAgent `
  -ConfigTemplate Production
```

Add `-InstallMode CustomPrintStack` to the shared-workstation script command
when the printer queue and native print stack should also be installed.

## Uninstall Commands

Self-contained installer path:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall
```

Plan-only self-contained uninstall:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall --plan-only
```

Run from the retained install tree, the extracted deployment bundle, or another
copy of the same release package:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1
```

Default uninstall removes machine-wide print/task components but leaves
`%ProgramData%\printRxer` in place.

To remove working data as well:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 -RemoveData
```

Self-contained installer equivalent:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall --remove-data
```

To remove most working data but retain logs and recipients:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 `
  -RemoveData `
  -KeepLogs `
  -KeepRecipients
```

## Detection Markers

Candidate detection checks for managed deployment:

```powershell
Get-ScheduledTask -TaskName 'PrintRxer Agent'
Test-Path "$env:ProgramData\printRxer"
```

Additional detection when `CustomPrintStack` is approved and installed:

```powershell
Get-Printer -Name 'printRxer'
Get-PrinterPort -Name 'printrx:'
Get-PrinterDriver -Name 'PrintRxer XPS Driver'
Test-Path 'C:\Windows\System32\PrintRxerPortMonitor.dll'
Test-Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Print\Monitors\PrintRxer Port Monitor'
```

Stronger detection for a pilot package should also check:

- scheduled task action points at the expected release's retained install tree
- `PrintRxer.Agent.exe self-test` passes with the scheduled task config
- release manifest SHA256 matches the package supplied to desktop engineering

## Likely Upgrade Strategy

For the pilot, prefer conservative uninstall/reinstall:

1. export or record current config if it has been locally customized
2. run `Uninstall-PrintRxer.ps1` without `-RemoveData`
3. install the new candidate package
4. restore or reapply the intended config and recipient file
5. run self-test, recipient validation, a harmless print test, a preferred
   `Send now` test, and a `Review in Outlook` inspection test

In-place reinstall may be acceptable for a controlled pilot because the install
scripts use `-Force` for the scheduled task and update the queue/driver/monitor
where possible. Config migration between retained installer trees is not yet a
formal upgrade contract.

## Rollback Path

Keep the previous approved installer or deployment bundle available.

Pilot rollback:

1. stop or uninstall the current candidate
2. leave `%ProgramData%\printRxer` in place unless data removal is intentional
3. reinstall the previous approved package
4. confirm the scheduled task points to the previous package's agent path
5. run self-test
6. print one harmless test page
7. confirm the picker and Outlook review flow

For VM-based pilot testing, prefer a VM snapshot before install and before each
upgrade rehearsal.

## Logs And Support Files

Installer and script logs are under the retained install tree:

- `bin\logs\Install-PrintRxer.log`
- `bin\logs\Install-PrintRxer.bootstrap.log`
- `bin\logs\Install-PrintRxerDriver.log`
- `bin\logs\Install-PrintRxerPortMonitor.log`
- `bin\logs\Install-PrintRxerPortMonitor.bootstrap.log`
- `bin\logs\Uninstall-PrintRxer.log`

Runtime logs, metadata, and transient working files are under `%ProgramData%\printRxer`:

- `%ProgramData%\printRxer\work\logs\printrxer-agent.log`
- `%ProgramData%\printRxer\work\archive\<status>\<job>\metadata.json`
- `%ProgramData%\printRxer\work\processing\<job>\*` while a job is active
- `%ProgramData%\printRxer\data\recipients`

Treat logs, metadata, recipient files, and any in-flight working files as
potentially sensitive clinical material.

For support triage and PHI-handling guidance, see
[OPERATIONS-RUNBOOK.md](OPERATIONS-RUNBOOK.md).

For pilot-machine validation evidence and sign-off, see
[PILOT-VALIDATION-MATRIX.md](PILOT-VALIDATION-MATRIX.md).

## Self-Contained Installer Lessons

The self-contained `.exe` is sufficient to install the managed agent and, when
`--custom-print-stack` is supplied, the printer queue and native print stack. It
does not need the bundle zip beside it because the bundle is embedded.

Two details are important for release review:

- the bundle must include the hidden scheduled-task launcher,
  `tools\Run-PrintRxerAgentHidden.vbs`;
- the installer must pass Windows command-line quoting to `powershell.exe`
  rather than PowerShell single-quote syntax for the `-File` path.

If the second point regresses, `powershell.exe` reports that the `-File` path
format is unsupported and the outer installer may show exit code `-196608`.
Extraction-only validation will not catch this by itself, because the embedded
files can be correct while the outer `.exe` launch path is still broken.

Every self-contained installer candidate therefore needs both:

- extract-only and manifest verification; and
- one real elevated `.exe` install using the intended options, followed by
  installed-state verification from the scheduled task working directory.

## To Confirm

- Enterprise packaging tool and final command wrapper, for example Intune,
  Configuration Manager, or another endpoint management platform.
- Enterprise code-signing certificate and trust distribution path.
- Final detection rule used by the endpoint management tool.
- Whether old `%ProgramData%\printRxer\installed\stage-*` trees should be
  pruned automatically during upgrade.
- Formal config migration policy between retained installer trees.
- Final runtime user identity model for managed deployment.
- Whether `%ProgramData%\printRxer` should ever be removed automatically during
  rollback, given archived clinical material.
