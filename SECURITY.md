# Security Notes

## Purpose

This document is written for internal review of the active Windows `printRxer` path.

It is meant to answer three practical questions:

1. what the active system does
2. where data can go
3. what risks still remain even if the code is behaving as designed

For a code-oriented review companion, see [docs/REVIEWER-GUIDE.md](docs/REVIEWER-GUIDE.md).

## System Boundary

The active system is the combination of:

- [agent/PrintRxer.Agent.cs](agent/PrintRxer.Agent.cs)
- [agent/Runtime/AppRuntime.cs](agent/Runtime/AppRuntime.cs)
- [agent/Outlook/OutlookMailer.cs](agent/Outlook/OutlookMailer.cs)
- [agent/README.md](agent/README.md)
- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
- [native/PrintRxer.Driver](native/PrintRxer.Driver)
- [installer/PrintRxer.Installer.cs](installer/PrintRxer.Installer.cs)
- [tools/](tools)

## Intended Use

`printRxer` is a workstation tool, not a hosted platform. It is intended to run on a trusted Windows PC where:

- the `printRxer` printer queue is installed locally
- Outlook is already installed and signed in
- the Windows user and Outlook profile are already part of the organization's normal controls
- recipient data is supplied locally as a CSV or workbook

In other words, `printRxer` is a narrow bridge from printing to Outlook, not a separate mail system.

## Main Security Properties

### 1. Local-first processing

Before Outlook is invoked, the active path keeps processing local to the workstation:

- the port monitor writes XPS jobs to `%ProgramData%\printRxer\work`
- the managed agent extracts text locally
- the managed agent renders the PDF locally
- recipient search uses a local curated file
- metadata-only archive records and logs are written locally

### 1a. App/data separation

New installs deliberately separate application files from runtime data:

- the application root contains the agent executable, scripts, config templates,
  docs, and static assets
- the runtime data root is `Paths.WorkingRoot`, normally
  `%ProgramData%\printRxer\work`
- recipient data remains under `%ProgramData%\printRxer\data\recipients`

When the application root is hosted under `%ProgramData%`, installer hardening
grants the runtime user read/execute access to the application files, not
modify access. The runtime user receives modify access only to the runtime data
root needed for `spool`, `incoming`, `processing`, `archive`, `logs`, and
`runtime.lock`.

### 2. No custom backend or relay in the active path

The active C# runtime does not contain a direct HTTP, Microsoft Graph, or raw SMTP send path.

The only mail handoff in the active runtime is through the local Outlook COM object model in `OutlookMailer`.

Practical meaning:

- there is no separate `printRxer` server that messages are uploaded to first
- there is no custom relay service hidden behind the application
- transport behavior comes from Outlook and the configured mailbox environment

### 3. Narrow dependency surface

The active path is intentionally small:

- C# managed agent
- native Windows port monitor and driver scaffold
- PowerShell build and install scripts
- local Outlook integration

The active agent does not rely on a third-party PDF library.

## Outbound Communication

This is the most important review topic.

### What `printRxer` itself does

The active managed agent:

- creates Outlook mail items through `Outlook.Application`
- populates recipient, subject, body, and attachment
- optionally selects the configured Outlook sending account
- saves, displays, or sends by calling Outlook methods

### What `printRxer` itself does not do

In the active path, `printRxer` does not:

- open raw SMTP connections
- call Microsoft Graph directly
- post job data to a custom HTTP endpoint
- upload PDFs to a cloud API owned by this project

### Important nuance about drafts and sending

When the user selects `Send now`, Outlook sends through the configured local Outlook profile. When the user selects `Review in Outlook`, Outlook may still sync that displayed item or draft according to the mailbox's existing Exchange or Microsoft 365 behavior.

That means:

- `printRxer` is not a no-network system in the broadest sense
- it is a no-custom-transport system in the active code path
- any network movement after handoff is performed by Outlook under the organization's existing mail controls

## Sensitive Data At Rest

Sensitive material can exist locally in:

- `%ProgramData%\printRxer\work\incoming`
- `%ProgramData%\printRxer\work\processing`
- `%ProgramData%\printRxer\work\archive`
- `%ProgramData%\printRxer\work\logs`
- `%ProgramData%\printRxer\data\recipients`

This may include:

- transient patient-identifiable prescription content while a job is active
- recipient addresses
- transient generated PDFs and extracted text while a job is active
- job metadata
- operational logs

Practical meaning:

- terminal-status archive folders are metadata-only by design, but the workstation
  should still be treated as holding sensitive clinical material while jobs are
  in flight and within retained logs and metadata
- normal disk encryption, access control, and retention policy still matter

## Identity And Account Model

- Installation is machine-wide and requires local administrator rights.
- The scheduled worker runs as the configured runtime Windows user.
- If `-RuntimeUser` is not supplied during setup, that runtime user defaults to the logged-in installer.
- Message identity comes from that user's Outlook profile unless an existing Outlook account is explicitly selected.

Practical meaning:

- there is no project-specific service account in the active design
- compromise of the Windows session or Outlook profile is already a wider
  endpoint/mailbox incident and would affect `printRxer`
- mailbox policy remains an organizational responsibility outside this repo

### Shared-workstation user/session model

Shared-workstation deployment should use `-PerUserInteractiveAgent`. This
registers an all-users interactive logon task and enables job-owner matching.
The agent still runs inside the logged-in user's own Windows session and uses
that user's Outlook profile.

The named-runtime-user posture remains available for narrow controlled testing:

- named workstation
- named runtime user
- that runtime user's Outlook profile
- one scheduled task principal
- one named user session for that controlled test

Do not implement a machine service that tries to control arbitrary Outlook
instances across user sessions. Do not introduce SMTP, Microsoft Graph, HTTP
relay, or another transport to bypass this session boundary.

Residual risk: submitting-user metadata is a local routing control, not a
cryptographic proof of clinical authorship. Workstations still need normal
endpoint controls, named user logins, and Outlook governance.

## Recipient Data Trust Model

Recipient data is treated as trusted process data, not as a hidden software
transport. It still needs ownership, validation, and correction governance.
Incorrect recipient data can cause misdirection even if the software behaves
correctly; that is a residual process risk rather than a claim that `printRxer`
can self-validate every pharmacy address.

## Dependencies And Supply Chain

### Active path

The active path is based on Windows platform components and local scripts.

## Security Review Follow-Up

An internal security review raised a number of concrete concerns. Those issues
have now been folded into this document so reviewers can see both the concern
and the mitigation in one place.

### 1. Working-directory ACL hardening

Concern:

- `%ProgramData%\printRxer` previously relied too heavily on inherited
  permissions
- that created risk of local privilege escalation, arbitrary overwrite via
  junction or symlink abuse, and cross-session data exposure on shared systems

Amelioration:

- [tools/Install-PrintRxerAgent.ps1](tools/Install-PrintRxerAgent.ps1) now
  pre-creates the working-directory tree and applies restrictive ACLs
- [tools/Install-PrintRxerPortMonitor.ps1](tools/Install-PrintRxerPortMonitor.ps1)
  now applies the same hardening when the monitor is installed separately
- in named-runtime-user mode, the hardened ACL model grants access to
  `SYSTEM`, `Administrators`, and the configured runtime user rather than the
  broad `Users` group
- in per-user interactive-agent mode, the runtime data tree may be writable by
  intended interactive users so each logged-in session can stage and process
  its own jobs; this broader write posture is paired with
  `Processing.RequireJobOwnerMatch = true`, per-user runtime locks,
  submitting-user metadata from the print subsystem, owner-mismatch checks,
  and owner-missing fail-closed behaviour
- the install scripts now apply directory ACEs and existing file ACEs
  separately; that prevents an explicit file from ending up with a protected
  but effectively empty DACL during a recursive hardening pass
- the agent installer now seeds a sample recipient file only when the
  configured recipient folder has no supported recipient files at all; an
  existing `.xlsx` or `.xlsm` workbook is now treated as a valid live source
- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
  now creates the root directory with explicit secure security attributes if it
  ever has to create that root itself

Practical effect:

- in named-runtime-user mode, this materially reduces the risk of another
  local user pre-creating or controlling the working root
- in per-user interactive-agent mode, ACLs alone are not the isolation model;
  owner metadata and owner matching are required to prevent one user session
  processing another user's job
- these controls reduce the chance of unrelated local users reading transient
  job payloads or retained metadata on the same machine, but do not replace
  endpoint controls
- it avoids a deployment-time regression where a live recipient workbook or log
  file could become unreadable to the task user after hardening

### 2. Runtime validation of working-directory safety

Concern:

- even with a hardened installer, a directory tree could later be replaced,
  weakened, or redirected

Amelioration:

- [agent/Common/Utilities.cs](agent/Common/Utilities.cs) now validates the
  working directories and recipient-data directory at startup
- the agent refuses broad write access for `Users`, `Authenticated Users`, or
  `Everyone` under protected `%ProgramData%` locations
- the agent also rejects reparse points in the working path
- the native port monitor now rejects existing reparse-point directories in its
  path handling

Practical effect:

- the running system now fails closed more readily if the local directory
  structure is unsafe

### 3. Safe XML parsing for XPS and workbook content

Concern:

- XML content from XPS or workbook packages was previously loaded through
  `XDocument.Load(stream)` without an explicit safe parser configuration

Amelioration:

- [agent/Common/Utilities.cs](agent/Common/Utilities.cs) now uses an explicit
  `XmlReaderSettings` configuration with DTD processing prohibited and external
  entity resolution disabled
- [agent/Recipients/RecipientRecord.cs](agent/Recipients/RecipientRecord.cs)
  and [agent/Rendering/XpsProcessing.cs](agent/Rendering/XpsProcessing.cs) now
  both flow package XML through that safer helper

Practical effect:

- this reduces XXE exposure and makes the XML loading behavior explicit rather
  than implicit

### 4. Removal of PowerShell-based print-job deletion

Concern:

- the agent previously built a PowerShell command string and invoked
  `Remove-PrintJob`

Amelioration:

- [agent/Runtime/AppRuntime.State.cs](agent/Runtime/AppRuntime.State.cs) now deletes queue
  entries through native Win32 spooler calls (`OpenPrinter` and
  `SetJob(JOB_CONTROL_DELETE)`)
- no shell command construction is required for this action anymore

Practical effect:

- this removes a command-construction surface from the active runtime

### 5. Disk-exhaustion safeguards

Concern:

- the port monitor accepted payloads without checking free disk space
- archived jobs could also accumulate indefinitely

Amelioration:

- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
  now enforces a minimum free-space floor before creating or extending captured
  payloads
- [agent/Runtime/AppRuntime.State.cs](agent/Runtime/AppRuntime.State.cs) now checks free disk
  space before rendering and writing processed output
- archive retention is now configurable in
  [config/printrxer.settings.sample.json](config/printrxer.settings.sample.json)
  through `Processing.ArchiveRetentionDays`
- when that retention value is configured above `0`, the agent prunes old
  archived job directories automatically

Practical effect:

- this does not make disk exhaustion impossible, but it gives the live path a
  clearer low-space failure mode and a configurable archive clean-up mechanism

### 5a. Large document and malformed input limits

Concern:

- very large, malformed, or pathological XPS/OXPS input could otherwise consume
  excessive workstation resources or leave the worker waiting indefinitely

Amelioration:

- `Processing.MaxInputBytes` defaults to 100 MB
- `Processing.MaxPageCount` defaults to 250 pages
- `Processing.MaxRenderedPixelsPerPage` defaults to 50 million pixels
- `Processing.JobPreparationTimeoutSeconds` and
  `Processing.RenderTimeoutSeconds` default to 180 seconds
- `Processing.MetadataGraceSeconds` lets the agent wait briefly for the port
  monitor to finish writing `metadata.json` before treating a job as suspicious

Practical effect:

- these limits are intentionally generous for normal prescription work
- an extreme or malformed job fails closed into the metadata-only failed archive
  where possible, and later jobs remain processable

Important nuance:

- to preserve current behavior on existing installations, archive pruning is
  only active when configured
- the sample configuration leaves archive pruning disabled by default, so an
  administrator must opt in explicitly

### 6. ReDoS reduction in phone extraction

Concern:

- phone-number detection previously relied on a more ambiguous regular
  expression

Amelioration:

- [agent/Recipients/RecipientTextExtraction.cs](agent/Recipients/RecipientTextExtraction.cs) now uses a deterministic
  phone-number scanner for sender extraction and phone-like line detection
  rather than the previous backtracking-prone pattern

Practical effect:

- this removes the reviewed phone-regex backtracking concern without changing
  the visible feature set

### 7. Secure installer extraction directory

Concern:

- the installer previously extracted its bundle into a predictable
  user-writable temporary directory before invoking the elevated PowerShell
  install step
- that left unnecessary room for directory pre-creation, tampering, or
  overwrite abuse by another local process

Amelioration:

- [installer/PrintRxer.Installer.cs](installer/PrintRxer.Installer.cs) now
  creates a dedicated staging root beneath the local temp directory using a
  cryptographically random identifier instead of the earlier timestamp plus
  short GUID pattern
- that staging directory is created with an explicit ACL for the current user,
  `SYSTEM`, and `Administrators`
- the installer now rejects reparse points in the staging tree before
  extraction or deletion
- the elevated PowerShell invocation now uses the fully qualified Windows
  PowerShell path rather than relying on `PATH` resolution

Practical effect:

- this materially reduces the risk of a local privilege-escalation path through
  installer staging-directory hijack

### 8. Migration away from `JavaScriptSerializer`

Concern:

- the managed agent previously used the older
  `System.Web.Script.Serialization.JavaScriptSerializer` implementation for
  configuration and metadata files

Amelioration:

- [agent/Common/Utilities.cs](agent/Common/Utilities.cs) now uses
  `DataContractJsonSerializer` for the active JSON read and write paths
- the serializer configuration is now explicit and maintained inside a small
  helper rather than relying on the older web-era serializer
- during live redeployment, the stricter serializer exposed a configuration
  compatibility issue because the existing config model types were not yet
  marked as data contracts
- that follow-up issue was corrected in
  [agent/Configuration/AppConfig.cs](agent/Configuration/AppConfig.cs) by marking the config
  types and members explicitly with `DataContract` and `DataMember`

Practical effect:

- this removes reliance on a deprecated JSON component without changing the
  visible configuration format
- it also makes the serialization contract explicit enough that a reviewer can
  see exactly which config members are accepted by the live runtime

### 9. Safer elevated-script argument handoff

Concern:

- several install and signing scripts previously rebuilt their own PowerShell
  command text and relaunched via `-EncodedCommand`
- while the earlier quoting was careful, that pattern is still fragile and
  harder for reviewers to reason about than a structured handoff

Amelioration:

- [tools/Install-PrintRxer.ps1](tools/Install-PrintRxer.ps1),
  [tools/Install-PrintRxerDriver.ps1](tools/Install-PrintRxerDriver.ps1), and
  [tools/Sign-PrintRxerBinary.ps1](tools/Sign-PrintRxerBinary.ps1) now pass
  relaunch arguments through temporary `CLIXML` option files
- the elevated process reads that structured file and then deletes it once it
  has been consumed

Practical effect:

- this removes the reviewed dynamic-command construction pattern from the main
  privilege-elevation path while preserving the existing install behavior

### 10. Full-path invocation of Windows system binaries

Concern:

- several scripts invoked `powershell.exe`, `cmd.exe`, or `icacls.exe` by bare
  name
- on Windows, that creates an avoidable path-hijack risk if a hostile process
  controls `PATH` or the current working directory in a surprising way

Amelioration:

- the active scripts now resolve those tools explicitly from `%WINDIR%` /
  `System32`
- this change was applied across the build, install, queue, installer-bundle,
  signing, and ACL-hardening scripts under [tools/](tools)

Practical effect:

- the live install and build path no longer depends on ambient `PATH`
  resolution for core Windows executables

### 11. Safer native staging-file creation semantics

Concern:

- the port monitor previously opened metadata and payload files with
  `CREATE_ALWAYS`
- that made overwriting easier than necessary in a high-privilege component,
  even though the surrounding directory controls were already being tightened

Amelioration:

- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
  now creates new staging files with `CREATE_NEW`
- the monitor still writes captured jobs as before, but it now expects those
  paths to be newly created rather than silently overwritten

Practical effect:

- this narrows the file-creation surface in the native `SYSTEM`-level capture
  component without changing the intended data flow

### 12. More explicit Outlook COM activation

Concern:

- the agent previously instantiated Outlook through the `Outlook.Application`
  ProgID
- ProgID-based activation is more vulnerable to registry redirection or COM
  hijack than a narrower, validated activation path

Amelioration:

- [agent/Outlook/OutlookMailer.cs](agent/Outlook/OutlookMailer.cs) now resolves Outlook by
  the known Outlook application CLSID
- before activation, it validates that the registered local server resolves to
  an `OUTLOOK.EXE` path beneath `Program Files` or `Program Files (x86)`

Practical effect:

- this does not eliminate all broader Windows COM-hijack risk, but it makes
  the expected activation target more explicit and auditable

### 13. CSPRNG use where unpredictability matters

Concern:

- the review noted that short GUID-derived identifiers are not ideal when the
  security goal is to make a staging path hard to guess

Amelioration:

- [installer/PrintRxer.Installer.cs](installer/PrintRxer.Installer.cs) now
  uses `RandomNumberGenerator` for the installer staging-directory token
- ordinary operational identifiers elsewhere in the system remain GUID-based
  where uniqueness, rather than secrecy, is the real requirement

Practical effect:

- the only path that depended on identifier unpredictability for security now
  uses a cryptographically stronger source

## Residual Risks

1. A user can still choose the wrong recipient.
2. Direct send from the curated picker is the preferred pilot action when
   enabled; it avoids exposing users to Outlook's free-text `To:` field during
   routine use. It remains visible in config, startup/self-test posture, and
   terminal metadata.
3. Local logs and retained job metadata can accumulate sensitive material over time,
   and transient payload files still exist while a job is in flight.
4. The current signing model is suitable for internal deployment but weaker than an organizationally trusted code-signing chain.
5. Outlook synchronization and mailbox configuration remain outside the direct control of this codebase.

## Recommended Controls

1. Use BitLocker on any machine running `printRxer`.
2. Restrict who can sign into that machine.
3. Keep Outlook limited to the intended clinical mailbox/profile.
4. Keep curated picker selection mandatory. Prefer `Send now` from the picker
   for routine use, with `Review in Outlook` available for inspection; avoid
   hidden automatic sending outside the picker.
5. Review archive-metadata retention and `%ProgramData%\printRxer\work\logs`
   regularly.
6. Keep only the current recipient file in `%ProgramData%\printRxer\data\recipients`.
7. Replace the self-signed certificate with an organizationally trusted certificate before broader rollout.
8. Test each release on a clean machine or VM before live deployment.

## What This Document Does Not Claim

This repository does not currently claim:

- independent certification
- formal penetration testing
- formal medical device approval
- zero-risk operation

The stronger and more accurate claim is that the active code path is intentionally narrow, locally inspectable, and designed to rely on the organization's existing Outlook environment rather than an additional third-party service.
