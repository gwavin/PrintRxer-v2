# Operations Runbook

## Purpose

Use this runbook for a small, centrally managed pilot of `printRxer`.

It is written for support analysts and desktop engineers. `printRxer` has two
install postures:

1. `AgentOnly`
   - default baseline
   - installs the managed agent, config, working root, and scheduled task
   - does not install the printer queue, driver, port, or native Windows port
     monitor
2. `CustomPrintStack`
   - explicit opt-in
   - adds the print queue, driver, port, and native Windows port monitor
   - enables the print-capture workflow:
     `print queue -> native Windows port monitor -> XPS on disk -> managed agent -> local Outlook COM handoff`

Do not use this runbook to introduce or troubleshoot any custom relay, SMTP
sender, Microsoft Graph sender, or separate backend. Those are outside the
active runtime design.

For shared clinical workstations, the install should also use
`-PerUserInteractiveAgent`. That registers an all-users interactive logon task,
keeps the agent in each logged-in user's own session, and enables job owner
matching so one user's agent does not process another user's print job.

For field-by-field config meanings and recommended live defaults, see
[CONFIGURATION.md](CONFIGURATION.md).

For pilot-machine pass/fail execution evidence, use
[PILOT-VALIDATION-MATRIX.md](PILOT-VALIDATION-MATRIX.md).

## PHI Handling

Treat all runtime evidence under `%ProgramData%\printRxer` as potentially
sensitive clinical information.

Support bundles are payload-minimised, not necessarily non-sensitive. By
default they should exclude prescription PDFs, XPS spool payloads, full archive
folders, Outlook messages, and the full recipient workbook/CSV. They may still
contain operational metadata such as job IDs, timestamps, selected recipient
names/emails, validation summaries, error details, machine state, and log
excerpts.

Recipient names/emails are generally public facility or process data and are
not PHI by themselves. However, support artefacts should still be reviewed
before sharing because metadata may become sensitive when combined with
patient/job context or incident details.

Collect first:

- affected workstation name and Windows user
- approximate print time and local time zone
- install method and artifact name, if known
- non-sensitive screenshots of printer, task, or install status
- self-test summary
- recipient validation summary
- relevant `printrxer-agent.log` lines around the incident window
- the specific job's `metadata.json`, when needed

Do not collect unless necessary:

- broad copies of all logs or all archive folders
- screenshots containing patient, prescription, or message content
- the full recipient workbook, unless the incident is about recipient data
- Outlook message bodies or attachments

Terminal-status archive folders are metadata-only by design. The bridge deletes
its transient XPS, extracted text, and PDF working files after handoff,
abandonment, or failure.

For routine support evidence collection, prefer the support bundle generator:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerSupportBundle.ps1
```

The support bundle deliberately excludes prescription PDFs, XPS spool payloads,
full archive folders, Outlook messages, and the full recipient workbook/CSV by
default. It includes a manifest naming what was collected and what was
deliberately excluded. Review the zip before sharing because log tails,
recipient names/emails, and validation summaries may still contain sensitive
operational details in context.

## Shared Workstation Checks

For a shared workstation candidate, confirm:

- the scheduled task principal is the all-users interactive task
- `Processing.RequireJobOwnerMatch` is `true`
- each pilot user can open Outlook once in their own Windows session
- the picker appears in the logged-in user's session
- jobs from another Windows user are ignored by the current user's agent
- ownerless committed jobs fail closed rather than being handed to Outlook

Do not implement or support cross-user Outlook automation as a workaround.

## Startup Checks

Run these on the target workstation after install, upgrade, restart, or support
handover.

Before install or reinstall, run preflight for the intended posture:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerInstallPreflight.ps1 `
  -InstallMode AgentOnly `
  -ConfigTemplate Production
```

Use `-InstallMode CustomPrintStack` only when the printer driver, port monitor,
and print queue are explicitly approved for that candidate machine.

```powershell
Get-Printer -Name 'printRxer' | Format-List Name,DriverName,PortName
Get-PrinterPort -Name 'printrx:' | Format-List Name,PortMonitor,Description
Get-ScheduledTask -TaskName 'PrintRxer Agent' | Format-List TaskName,State
Get-ScheduledTaskInfo -TaskName 'PrintRxer Agent' |
  Format-List LastRunTime,LastTaskResult,NextRunTime
```

Resolve the installed agent and config from the scheduled task:

```powershell
$action = (Get-ScheduledTask -TaskName 'PrintRxer Agent').Actions[0]
$installRoot = $action.WorkingDirectory
$agentExe = Join-Path $installRoot 'bin\PrintRxer.Agent.exe'
$configPath = Join-Path $installRoot 'config\printrxer.settings.json'
```

Run the built-in checks from the installed agent:

```powershell
& $agentExe self-test --config $configPath --output 'C:\ProgramData\printRxer\work\logs\self-test.txt'
& $agentExe validate-recipients `
  --config $configPath `
  --max-age-days 30 `
  --output 'C:\ProgramData\printRxer\work\logs\recipient-validation.txt'
```

Check that the agent log has a recent startup line:

```powershell
Get-Content 'C:\ProgramData\printRxer\work\logs\printrxer-agent.log' -Tail 40
```

Expected startup evidence includes `Worker started in watch mode.` followed by
`Incoming job watcher enabled`, or, for a one-off support run,
`Worker started in process-once mode.`. If the watcher cannot be enabled, the
agent logs a warning and continues using the configured polling interval.

## Triage Workflow

1. Bound the case: workstation, user, print time, and whether Outlook was open.
2. Run startup checks and the built-in self-test.
3. Confirm the `printRxer` printer, `printrx:` port, and `PrintRxer Agent`
   scheduled task exist.
4. Inspect `printrxer-agent.log` around the affected time.
5. Find the matching job folder under `%ProgramData%\printRxer\work\archive`.
6. Inspect only that job's `metadata.json` if log lines are not enough.
7. Record the action taken and whether any additional PHI-bearing system
   records, such as Outlook items or the source prescribing system, had to be
   opened.

## When To Inspect Runtime Artifacts

### `printrxer-agent.log`

Inspect this first for:

- worker startup or restart
- recipient file load problems
- Outlook COM activation or message creation errors
- recovered jobs after downtime
- failed render or archive moves
- archive pruning messages
- queue cleanup warnings

The log is line-oriented text. It is useful for timing and error context, but it
is not a complete SIEM event stream.

The active log is capped by local rotation. By default the agent writes to
`printrxer-agent.log`, rotates it at 10 MB, and keeps
`printrxer-agent.1.log` through `printrxer-agent.5.log`. Rotation is best-effort
and must not block print processing.

### `metadata.json`

Inspect this for a specific job when you need to know:

- whether the picker was required
- selected curated recipient
- user action: `SendNow` or `ReviewInOutlook`
- final result such as `Sent`, `Displayed`, `DraftSaved`, `PickerRequired`,
  or `Failed`
- recovery flags such as `RecoveryReviewRequired` and `RecoveryReason`
- failure details captured in `Error`

Useful fields include `Status`, `SelectionWindowRequired`,
`ManualSelectionEmail`, `ManualSelectionAction`, `ActualRecipient`,
`EntryId`, `RecoveryReviewRequired`, `RecoveryReason`, `ArchiveContents`, and
`PayloadDisposition`.

## Common Incidents

### Install Failure

Check:

- installer or PowerShell error output
- whether the shell was elevated
- whether the target user was passed with `-RuntimeUser`, if needed
- whether the signed driver catalog exists before packaging
- the actual application root from the scheduled task working directory
- if the self-contained installer was used, whether
  `%ProgramData%\printRxer\installed` contains the retained runtime tree
- if installed from a source checkout or script-based deployment,
  `%ProgramData%\printRxer\installed` may not exist; record the actual app root
  instead
- whether `%ProgramData%\printRxer` ACLs match the selected user model:
  SYSTEM, Administrators, and the configured runtime user for
  named-runtime-user mode, or intended interactive-user write access paired
  with owner matching for `-PerUserInteractiveAgent`

See [PACKAGING-SPEC.md](PACKAGING-SPEC.md) and
[../DEPLOYMENT.md](../DEPLOYMENT.md) for the install footprint.

### Queue Missing

Run:

```powershell
Get-Printer -Name 'printRxer'
Get-PrinterPort -Name 'printrx:'
Get-PrinterDriver -Name 'PrintRxer XPS Driver'
```

If any are missing, treat this as an install or rollback issue. Do not create a
different queue, port, or driver path during support unless the install scripts
are being deliberately rerun.

### Outlook Activation Failure

Run self-test and inspect the Outlook-related checks. Confirm:

- Outlook is installed
- the intended Windows user is logged in interactively
- the intended Outlook profile is already configured
- the scheduled task is running as the intended runtime user, or as the
  per-user interactive task on shared workstations

The application uses local Outlook COM handoff. Do not switch to SMTP, Graph, or
another transport to work around Outlook activation.

If `SendUsingAccountSmtp` is configured, also confirm the built-in self-test can
match that exact SMTP address in the current Outlook profile. A configured but
missing account now fails closed instead of silently falling back to the wrong
Outlook account.

### Recipient File Problem

Run recipient validation and inspect the output:

```powershell
& $agentExe validate-recipients `
  --config $configPath `
  --max-age-days 30 `
  --output 'C:\ProgramData\printRxer\work\logs\recipient-validation.txt'
```

Confirm the intended workbook or CSV is under:

`%ProgramData%\printRxer\data\recipients`

The default preferred filename prefix is:

`HM Recipients List`

Keep one current intended recipient file where practical. Avoid leaving old,
ambiguous files in the folder because support staff may not know which file was
intended.

### Unmatched Recipient Or Cancelled Picker

This is often expected behavior. The active workflow requires the foreground
picker before Outlook handoff.

Check:

- `SelectionWindowRequired`
- `ManualSelectionEmail`

The user must choose an address from the curated recipient list. There is no
free-form recipient entry in the active picker.

### Picker Cancelled

Cancelled or unselected jobs are archived for follow-up rather than sent
silently.

Check:

- archive path under `archive\unmatched`
- `Status`
- absence of `ManualSelectionEmail`
- log line stating the job was archived because no curated recipient was
  selected

### Picker Timed Out

If the picker stays open without keyboard or mouse activity, it now closes
automatically after the configured inactivity timeout and archives the job for
follow-up.

Check:

- `Status` equal to `PickerTimedOut`
- `SelectionWindowOutcome` equal to `TimedOut`
- `SelectionWindowTimeoutSeconds`
- `SelectionWindowTimedOutAt`
- `PayloadDisposition` equal to `DeletedAfterAbandonment`
- log line stating the picker closed after the inactivity timeout

### Failed Render Or Failed Archive Move

Check:

- `archive\failed\<job>\metadata.json`
- `Error` in metadata
- `ERROR` lines in `printrxer-agent.log`
- free disk space under `%ProgramData%`
- whether the XPS, PDF, or text files still exist because the incident is
  happening before terminal cleanup

If render quality or missing document content must be inspected, do that only
while the job is still active or during a controlled reproduction. Terminal
archive folders are metadata-only.

### Archive Or Log Growth

Archive pruning is controlled by `Processing.ArchiveRetentionDays` in config. A
value of `0` disables archive pruning. The production sample currently sets it
to `30`.

Known limitation: the main agent log is a text file and this repo does not yet
document a formal log rotation policy.

For normal pilot installs, keep `Logging.VerboseConsole` set to `false` unless
you are temporarily troubleshooting interactively.

### Recovery After Interruption Or Restart

On startup, the agent moves stale jobs from `processing` back to `incoming`
after a short threshold and logs:

`Recovered stale job from processing back to incoming: <job>`

Recovered jobs should still go through the picker. Check metadata for:

- `RecoveryReviewRequired`
- `RecoveryReason`
- `SubmittingUser`
- `SubmittingUserSid`

## Restart And Recovery

Prefer the installed restart helper when it is available in the retained runtime
tree or source checkout:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Restart-PrintRxerAgent.ps1
```

For direct scheduled-task recovery:

```powershell
Stop-ScheduledTask -TaskName 'PrintRxer Agent' -ErrorAction SilentlyContinue
Get-Process -Name 'PrintRxer.Agent' -ErrorAction SilentlyContinue | Stop-Process -Force
Start-ScheduledTask -TaskName 'PrintRxer Agent'
```

Then check:

```powershell
Get-ScheduledTaskInfo -TaskName 'PrintRxer Agent' |
  Format-List LastRunTime,LastTaskResult
Get-Content 'C:\ProgramData\printRxer\work\logs\printrxer-agent.log' -Tail 40
```

If jobs were interrupted, expect recovery log lines and picker review before
Outlook handoff.

## Pharmacy Recipient File Maintenance

1. Place the approved recipient CSV or workbook under
   `%ProgramData%\printRxer\data\recipients`.
2. Prefer the configured filename prefix, currently `HM Recipients List`.
3. Keep a clear record of who supplied the file and when.
4. Run `validate-recipients` and the recipient governance report after every
   recipient file update.
5. Review duplicate, inactive, blank, or malformed email entries before pilot
   use.
6. Do not email or attach the full recipient workbook to a support ticket unless
   recipient-data inspection is required.
7. Keep a named local owner or team for pharmacy-address corrections. Users
   should report incorrect or outdated pharmacy entries through that route, and
   the owner should approve updates before replacing the maintained recipient
   file.

Generate a safe governance report without copying the full recipient workbook:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerRecipientGovernanceReport.ps1
```

The report records the source filename, SHA-256 hash, freshness, configured
column mapping, row counts, invalid/missing email counts, and duplicate group
counts. It does not list all recipient rows by default.

## Known Limitations And Observability Gaps

- There is no centralized telemetry or remote health dashboard.
- The main log is useful but not structured as a complete audit event stream.
- Per-job `metadata.json` is more structured than the main log, but it still
  lives locally with the job artifacts.
- Outlook delivery state after handoff is owned by Outlook and the configured
  mail environment, not by `printRxer`.
- Archive pruning is configurable, but a formal log rotation and retention
  policy still needs agreement.
- Enterprise endpoint-management detection rules are documented as candidates,
  not finalized policy.
- Clean-machine validation remains a manual release checklist item until the
  pilot owner records actual matrix results.

## To Confirm

- Support owner, escalation path, and expected response time during pilot.
- Whether support bundles may ever include PDFs or extracted text, and who can
  approve that.
- Final log retention and rotation policy.
- Recipient workbook owner, update cadence, and approval process.
- Endpoint-management detection rule and remediation command.
- Whether retained installer trees under `%ProgramData%\printRxer\installed`
  should be pruned automatically during upgrade.
- Formal config migration policy between pilot releases.

## Rollback Evidence

For uninstall or rollback support cases, prefer a plan/report/verifier sequence:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 -PlanOnly
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerUninstallState.ps1
```

Retain the JSON reports generated under `bin\logs` or the chosen report path.
The uninstall report records component status and prior/final Print Spooler
state. Working data is preserved unless `-RemoveData` is explicitly used.
Recipient data is preserved even during data removal unless `-RemoveRecipients`
is explicitly used with `-RemoveData`.

## Install Evidence

After install or upgrade, retain the installer JSON report from `bin\logs` or
the chosen `-ReportPath`. It records the requested install mode, runtime user,
major install steps, config path, agent path, scheduled task state, running
agent state, and printer-stack state when `CustomPrintStack` is used.

Verify the current machine state with:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerInstalledState.ps1 -InstallMode AgentOnly
```

Use `-InstallMode AgentOnly` for agent-only deployments where the custom printer
queue, driver, port, and port monitor are intentionally absent.
Use `-InstallMode CustomPrintStack` only when those components are explicitly in
scope for the installed candidate.

## Package Evidence

For a repeatable local pre-release sweep, run:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerReleaseGate.ps1
```

The release gate writes a single JSON summary and links to sub-reports for the
checks it runs. It is non-destructive by default; installed-machine validation,
manifest verification, and installer extraction checks are opt-in through
parameters.

Before installing from a release bundle, verify the generated release manifest:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerReleaseManifest.ps1 `
  -ManifestPath '<path-to-release-manifest.json>'
```

The verifier checks listed artifact hashes, required bundle entries, package-root
files when present in the manifest, and accidental inclusion of live workstation
config or live recipient data. Use `-AllowCurrentConfig` or
`-AllowCurrentRecipients` only for explicitly approved internal test packages.

When the driver catalog is not signed, `New-PrintRxerDeploymentBundle.ps1` may
be run with `-AllowUnsignedDriverPackageForAudit` to generate a clearly marked
non-distribution audit bundle. The bundle name must contain `NON-DISTRIBUTION`
or `audit`, and the bundle carries `NON-DISTRIBUTION-AUDIT-BUNDLE.md`. This mode
is for package-composition checks only and must not be used for pilot install or
clinical deployment.

For self-contained installer candidates, verify the embedded bundle extraction
before using the installer on a clean VM:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerInstallerExtraction.ps1 `
  -InstallerPath '<path-to-installer.exe>' `
  -ManifestPath '<path-to-installer-manifest.json>'
```

The verifier runs the installer with `--extract-only`, checks the extracted
layout, rejects accidental live config or recipient data by default, and can
delegate hash checks to `Test-PrintRxerReleaseManifest.ps1`.

When signing or a complete driver package is unavailable, the installer builder
may be run with `-AllowUnsignedDriverPackageForAudit`. The installer name must
contain `NON-DISTRIBUTION` or `audit`, and the generated installer must be used
only for extract-only/package-evidence testing.
