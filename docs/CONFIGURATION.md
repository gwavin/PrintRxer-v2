# Configuration Guide

## Purpose

This guide explains the `printRxer` configuration surface that is worth
changing on purpose.

It is not a redesign guide. The custom print-stack runtime stays:

`print queue -> native port monitor -> XPS on disk -> managed agent -> local Outlook COM handoff`

Do not use configuration changes to introduce a backend, relay, SMTP sender, or
Microsoft Graph sender.

The default install posture is `AgentOnly`. It installs the managed agent,
configuration, working root, and scheduled task, but it does not install the
printer queue, driver, port, or native Windows port monitor. The custom
print-capture path requires explicit `CustomPrintStack` installation.

## Shared-Workstation Mode

For shared clinical workstations, install with `-PerUserInteractiveAgent`. That
sets `Processing.RequireJobOwnerMatch` to `true`, registers an all-users
interactive logon task, and keeps Outlook automation inside each logged-in
user's own Windows session.

Do not configure this build on the assumption that one machine service can
attach safely to arbitrary Outlook instances across user sessions.

## Recommended Live Baseline

For an installed pilot workstation, prefer these settings unless there is a
site-specific reason to change them:

```json
{
  "Mail": {
    "SendMode": "Display",
    "UnmatchedMode": "Picker",
    "AllowDirectSend": true,
    "RecipientOverride": "",
    "Cc": "",
    "Bcc": "",
    "SendUsingAccountSmtp": ""
  },
  "Processing": {
    "PollIntervalSeconds": 5,
    "PickerInactivityTimeoutSeconds": 180,
    "ArchiveRetentionDays": 30,
    "MinimumFreeDiskBytes": 268435456,
    "MaxInputBytes": 104857600,
    "MaxPageCount": 250,
    "MaxRenderedPixelsPerPage": 50000000,
    "JobPreparationTimeoutSeconds": 180,
    "RenderTimeoutSeconds": 180,
    "MetadataGraceSeconds": 10
  },
  "Logging": {
    "VerboseConsole": false,
    "MaxLogBytes": 10485760,
    "MaxLogFiles": 5
  }
}
```

Why:

- `SendMode: Display` remains the safe non-picker fallback; the normal picker
  path prefers the explicit `Send now` action after a curated recipient is
  selected.
- `UnmatchedMode: Picker` keeps curated recipient selection in the foreground.
- `AllowDirectSend: true` keeps the explicit `Send now` button available and
  makes it the preferred picker action. `Review in Outlook` remains available
  for inspection.
- blank `RecipientOverride`, `Cc`, and `Bcc` avoid hidden routing.
- `ArchiveRetentionDays: 30` prevents uncontrolled local archive growth.
- terminal-status archive folders retain metadata only; they do not keep local
  prescription payload files
- `MinimumFreeDiskBytes: 268435456` keeps a 256 MB reserve so jobs fail closed
  when the disk is too full.
- `VerboseConsole: false` is a better fit for the scheduled background agent.
- `MaxLogBytes: 10485760` and `MaxLogFiles: 5` keep the active runtime log
  capped with five local rotated logs.

## Settings Worth Changing Carefully

### Printer

Leave `Printer.Name`, `Printer.DriverName`, and `Printer.PortName` alone unless
you are deliberately changing the local printer install.

### Paths

- `Paths.WorkingRoot` should normally be `%ProgramData%\printRxer\work`.
- `Paths.RecipientsCsvPath` should stay under
  `%ProgramData%\printRxer\data\recipients`.

This separates runtime data from application files while keeping recipient data
in its existing governed process-data location.

Likely installed locations:

- application root: resolve from the scheduled task `WorkingDirectory`; it
  contains `bin\`, `config\`, `tools\`, and related package files
- runtime data root: `%ProgramData%\printRxer\work`
- recipient source: `%ProgramData%\printRxer\data\recipients`

On a self-contained installer deployment, the app root may be under
`%ProgramData%\printRxer\installed`. On source or script-based installs, the app
root may be the checkout or extracted bundle location. Always resolve the
actual app root from the scheduled task action and working directory when
supporting an installed machine.

### Recipients

These fields exist so `printRxer` can read the maintained Healthmail workbook or
CSV without code changes:

- `NameColumn`
- `EmailColumn`
- `MatchTermsColumn`
- `ActiveColumn`
- `AliasSeparator`
- `PreferredFilePrefix`
- `MinimumAliasLength`

Only change them when the recipient source format changes. They are data-shape
settings, not workflow settings.

### Mail

- `SendMode`
  - `Display` is the recommended config default because normal sending is
    controlled by the picker action, not by hidden config.
  - `Send` should only be used for tightly controlled non-picker workflows. Do
    not use it to make normal prescription jobs auto-send.
  - `SaveDraft` is available for controlled workflows but is not the normal
    pilot path.
- `UnmatchedMode`
  - `Picker` is the normal setting.
  - `Archive` skips the picker and archives the job for follow-up; do not use
    this as a quiet routing shortcut.
- `AllowDirectSend`
  - `true` is the preferred pilot posture: users select a curated recipient and
    send directly from the picker.
  - `false` removes direct send and leaves `Review in Outlook` only.
- `RecipientOverride`, `Cc`, `Bcc`
  - normally leave these blank
  - use them only for tightly controlled testing or explicitly approved routing
- `CustomMessage`
  - optional fixed note appended through `{UserMessageBlock}`
- `SendUsingAccountSmtp`
  - normally leave this blank
  - set it only when the workstation has multiple Outlook accounts and the send
    account must be pinned to one exact SMTP address
  - when set, `printRxer` now fails the handoff and the self-test fails if that
    exact Outlook account is not present in the current profile

### Rendering

- `Dpi: 150` and `JpegQuality: 85` are the current balanced defaults.
- Raise them only if there is a demonstrated document quality problem.
- Higher values increase attachment size and render time.

### Processing

- `PollIntervalSeconds: 5` is the normal fallback watcher interval.
- `PickerInactivityTimeoutSeconds: 180` closes the recipient picker after 3
  minutes without keyboard or mouse activity.
- `ArchiveRetentionDays: 30` is the recommended live value.
  - `0` disables pruning of metadata-only archive records.
- `MinimumFreeDiskBytes: 268435456` reserves 256 MB of free space.
- `MaxInputBytes: 104857600` allows inputs up to 100 MB.
- `MaxPageCount: 250` bounds accidental or malicious very-large documents.
- `MaxRenderedPixelsPerPage: 50000000` bounds per-page render memory.
- `JobPreparationTimeoutSeconds: 180` bounds text extraction and preparation.
- `RenderTimeoutSeconds: 180` bounds PDF rendering waits.
- `MetadataGraceSeconds: 10` lets the port monitor finish writing
  `metadata.json` before a missing marker is treated as suspicious.
- `RequireJobOwnerMatch: true` is used by the per-user interactive-agent
  install posture. Each agent processes only jobs whose submitting-user metadata
  matches the current Windows user.

These limits are intentionally generous. They are operational safety controls
for extreme or malformed input, not normal prescription constraints.

### Logging

- `VerboseConsole: false` is recommended for scheduled-task installs.
- `MaxLogBytes` controls when `printrxer-agent.log` is rotated. Values less
  than or equal to zero use the default 10 MB cap.
- `MaxLogFiles` controls how many rotated local logs are retained. Missing or
  zero values use the default of 5; negative values retain no rotated logs.
- Turn it on temporarily for local troubleshooting when you genuinely need live
  console output.

## Template Fields

The mail subject, body, and attachment name templates support token expansion.
The most useful current tokens are:

- `{SenderFacilitySubjectSegment}`: facility name plus trailing ` - ` when a
  facility is available
- `{SenderFacility}`: extracted facility name
- `{SenderName}`: extracted prescriber name
- `{SenderPhone}`: extracted phone number
- `{PatientName}`: extracted patient name
- `{GeneratedAt}`
- `{GeneratedAtDate}`
- `{GeneratedAtTime}`
- `{GeneratedAtFile}`
- `{SenderFileLabel}`: sanitized sender/facility label for attachment names
- `{AttachmentName}`: final attachment file name
- `{RecipientName}` and `{RecipientEmail}`: available after the user chooses a
  curated recipient

Useful line-format tokens for mail bodies:

- `{PatientNameLine}`
- `{SenderNameLine}`
- `{SenderFacilityLine}`
- `{SenderPhoneLine}`
- `{UserMessageBlock}`

These line tokens already include their own labels and trailing line breaks when
data is present.

Legacy aliases retained for compatibility include:

- `{HospitalName}`
- `{HospitalNameSubject}`
- `{HospitalNameSubjectSegment}`

Prefer the `SenderFacility...` tokens in new templates.

## Current Live Template Shape

The current live config uses:

- subject: `MN-CMS - {SenderFacilitySubjectSegment}Electronically transmitted Rx`
- body:

  ```text
  Hi,

  Please see the attached electronically transmitted prescription.
  {PatientNameLine}{SenderNameLine}{SenderFacilityLine}{SenderPhoneLine}
  {UserMessageBlock}Kind regards,
  MN-CMS
  ```

- attachment: `Rx-{GeneratedAtFile}-{SenderFileLabel}.pdf`

This keeps the facility in the subject, the patient and prescriber in the body,
and keeps medication names out of the body unless a maintainer intentionally
reintroduces them in a template.

## Validation After Config Changes

After any non-trivial config change, run:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Build-PrintRxerAgent.ps1
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerAgent.ps1
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerMailTemplates.ps1
.\bin\PrintRxer.Agent.exe self-test --config .\config\printrxer.settings.json
.\bin\PrintRxer.Agent.exe validate-recipients --config .\config\printrxer.settings.json --max-age-days 30
```

On an installed workstation, also run:

```powershell
Get-Content 'C:\ProgramData\printRxer\work\logs\printrxer-agent.log' -Tail 40
```

If `SendUsingAccountSmtp` is set, confirm the self-test reports a successful
match against the intended Outlook account before any live use.
