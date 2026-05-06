# Safety Case

## Purpose

This document is a narrative safety case for the active `printRxer` system.

It is written to help a technically competent reviewer answer a practical
question:

> Is the current design narrow, understandable, and controlled enough to be
> considered for internal clinical use, subject to local governance and
> deployment controls?

This is not a formal certification dossier. It is an internal argument for
discussion, review, and assurance-building.

## System Under Consideration

The active system is the Windows workstation path described in:

- [README.md](README.md)
- [DESIGN.md](DESIGN.md)
- [SECURITY.md](SECURITY.md)
- [docs/REVIEWER-GUIDE.md](docs/REVIEWER-GUIDE.md)

The key active components are:

- [agent/PrintRxer.Agent.cs](agent/PrintRxer.Agent.cs)
- [agent/Runtime/AppRuntime.cs](agent/Runtime/AppRuntime.cs)
- [agent/Outlook/OutlookMailer.cs](agent/Outlook/OutlookMailer.cs)
- [agent/README.md](agent/README.md)
- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
- [installer/PrintRxer.Installer.cs](installer/PrintRxer.Installer.cs)
- [tools/Install-PrintRxer.ps1](tools/Install-PrintRxer.ps1)

## Intended Use

`printRxer` was built for MN-CMS to facilitate the emailing of prescriptions
from a local Windows workstation to the intended pharmacy Healthmail address.
It is an interim workflow bridge, not a full e-prescribing platform or a final
national solution.

In its intended use:

1. a prescription is printed from Cerner PowerChart to the local `printRxer`
   queue
2. the print job is captured locally as XPS
3. the job is converted locally to PDF
4. the local pharmacy recipient file is loaded for picker search
5. the user chooses the intended pharmacy recipient in the foreground picker
6. the message is handed to the user's existing Outlook profile, either for
   direct Outlook send or as a displayed review item, depending on the user's
   picker action

The design intent is to act as a bridge from Cerner PowerChart to Outlook while
avoiding unnecessary third-party infrastructure. It reduces the need for manual
Outlook/address-list hunting, but it does not remove the user's responsibility
to choose the correct pharmacy.

## Top-Level Safety Claim

The top-level claim for the current design is:

> When deployed on a trusted Windows workstation with an appropriately
> configured Outlook profile and local operational controls, `printRxer`
> presents a narrow and inspectable path from printing to Outlook that does not
> introduce a hidden project-operated relay or custom outbound transport layer.

This claim is narrower, and more defensible, than saying the system is
"guaranteed safe." The argument is that risks are visible, bounded, and
mitigated in ways a reviewer can inspect directly.

## Why This Claim Is Plausible

### 1. The active data path is local until Outlook handoff

The active runtime:

- captures jobs to `%ProgramData%\printRxer`
- extracts text locally
- renders PDFs locally
- loads recipients from a local CSV or workbook
- writes logs and metadata locally

Evidence:

- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
- [agent/Runtime/AppRuntime.cs](agent/Runtime/AppRuntime.cs)
- [agent/Configuration/AppConfig.cs](agent/Configuration/AppConfig.cs)

### 2. The active runtime does not implement a hidden custom transport

The active C# path does not contain direct Microsoft Graph, raw SMTP, or custom
HTTP upload logic.

The active mail handoff is through Outlook COM in `OutlookMailer`.

Evidence:

- [agent/Outlook/OutlookMailer.cs](agent/Outlook/OutlookMailer.cs)
- [agent/README.md](agent/README.md)
- [docs/REVIEWER-GUIDE.md](docs/REVIEWER-GUIDE.md)

### 3. The workflow requires curated recipient selection before Outlook

The system does not preselect the delivery target from the printed content.

The user must choose from the curated local recipient list before the agent
opens Outlook. An administrator can explicitly configure noninteractive archive
mode for diagnostics or offline follow-up, but the live code does not silently
pick a recipient in either case.

Recovered in-flight jobs also require picker review rather than silently opening
Outlook.

Evidence:

- picker-required handling in [agent/Runtime/AppRuntime.JobProcessing.cs](agent/Runtime/AppRuntime.JobProcessing.cs)
- curated-list UI in [agent/Recipients/RecipientPicker.cs](agent/Recipients/RecipientPicker.cs)

### 4. The design deliberately reuses the existing Outlook environment

Rather than adding a second mail stack, `printRxer` relies on the user's
existing Outlook profile.

That means mail identity, mailbox policy, retention, and downstream delivery
controls remain within the organization's existing Microsoft environment.

This does not remove risk, but it avoids creating an additional bespoke mail
service.

## Principal Hazards

The main hazards in this workflow are not mysterious. They are the expected
hazards of a local print-to-mail bridge.

### Hazard 1: Misaddressed prescription

Description:

- a prescription could be sent to the wrong recipient if a user chooses the
  wrong target

Current controls:

- recipient search is limited to the local curated recipient file
- all jobs require curated-list picker selection before Outlook
- the clean deployment path defaults to picker-first `Display`
- the user reviews the Outlook item before the final send

Residual risk:

- a user can still pick the wrong address
- a user can still send to the wrong address after review

### Hazard 2: Unintended transmission without review

Description:

- a message could be sent without sufficient operator review

Current controls:

- picker selection is required before Outlook opens
- `Display` is the sample default after picker selection
- recovered jobs are explicitly held for review

Residual risk:

- users can still approve a message too quickly after Outlook opens it for review

### Hazard 3: Hidden or unknown outbound path

Description:

- a reviewer may worry that the application sends data to an unknown server

Current controls:

- the active path is inspectable in a small number of source files
- the active runtime uses Outlook COM rather than a custom HTTP, Graph, or SMTP
  implementation
- the reviewer guide includes audit commands to inspect this claim directly

Residual risk:

- once Outlook has the item, Outlook may sync or send according to mailbox
  policy
- this is an Outlook/environment risk, not a hidden `printRxer` transport path

### Hazard 4: Local exposure of sensitive data at rest

Description:

- transient captured jobs, transient generated PDFs, logs, and retained job
  metadata can remain on disk

Current controls:

- the working directories are well-defined and inspectable
- terminal-status archive folders are metadata-only
- archive and log locations are documented
- cleanup and hardening guidance is included in the deployment and security docs

Residual risk:

- local PHI remains a real workstation risk
- disk encryption, access control, and retention policy are still required

### Hazard 5: Silent loss after interruption or crash

Description:

- a job could be lost or sent in an unsafe state after interruption

Current controls:

- jobs move through explicit `incoming`, `processing`, and `archive` folders
- stale jobs in `processing` are recovered back to `incoming`
- recovered jobs are held for review rather than silently transmitted

Residual risk:

- operational failure is still possible, but the design favors visible recovery
  over silent disposal

## Safety Controls Summary

The active design contains the following practical controls:

1. local-first processing before Outlook handoff
2. local recipient file rather than remote lookup
3. narrow active dependency surface
4. picker-first default configuration
5. explicit curated-list recipient selection before Outlook handoff
6. recovery review for stale in-flight jobs
7. explicit on-disk archive categories for sent, draft, unmatched, and failed
   metadata records
8. inspectable source code for the active runtime path

## Assumptions And Preconditions

This safety argument depends on several assumptions.

It assumes:

1. the workstation itself is trusted and appropriately managed
2. Outlook is already installed and configured within the HSE environment
3. the intended mailbox and downstream delivery path are correct
4. the recipient file is curated and maintained correctly
5. local access to `%ProgramData%\printRxer` is governed appropriately for the
   workstation's role
6. operators understand that the system does not choose the recipient for them;
   they must choose the recipient in the picker
7. the selected runtime model is validated on the target workstation type:
   either named-runtime-user/named-workstation or explicit per-user interactive
   shared-workstation deployment

If these assumptions are false, the safety case weakens materially.

## User/Session Model

The build supports a controlled named-runtime-user model and an explicit
per-user interactive shared-workstation model.

For shared workstations, the agent must run inside the logged-in user's Windows
session and use that user's Outlook profile. Captured print jobs must include
owner metadata, and the agent must process only jobs owned by the current
Windows user. Ownerless jobs fail closed in this mode.

This does not remove the need for local pilot evidence. Shared-workstation
deployment should be validated with representative HSE logon behaviour,
Outlook profile state, print capture, picker foregrounding, and support logs.

## Evidence Available To A Reviewer

A reviewer can inspect the following directly:

- [docs/REVIEWER-GUIDE.md](docs/REVIEWER-GUIDE.md): code-oriented inspection path
- [SECURITY.md](SECURITY.md): trust boundaries and residual risks
- [DESIGN.md](DESIGN.md): active architecture description
- [DEPLOYMENT.md](DEPLOYMENT.md): deployment controls and defaults
- [agent/README.md](agent/README.md): managed-agent source map
- [agent/Runtime/AppRuntime.cs](agent/Runtime/AppRuntime.cs): active processing flow entry
- [agent/Outlook/OutlookMailer.cs](agent/Outlook/OutlookMailer.cs): Outlook handoff
- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c): local capture path

The audit commands in [docs/REVIEWER-GUIDE.md](docs/REVIEWER-GUIDE.md) are
included specifically so that a reviewer does not have to accept the narrative
on trust alone.

## What This Safety Case Does Not Claim

This document does not claim:

- that the system is risk-free
- that the system has already undergone formal external certification
- that Outlook behavior is fully controlled by this repository
- that local workstation compromise is prevented by this code alone

It also does not claim that `SaveDraft` means "no network ever." A saved Outlook
draft may still synchronize through the existing mailbox platform.

## Overall Conclusion

The current `printRxer` design supports a reasonable internal safety argument:

- it is narrow in scope
- its active runtime path is inspectable
- it avoids introducing a hidden project-specific relay or transport service
- it uses review-oriented fallbacks when certainty is low
- its remaining risks are understandable and mostly located where one would
  expect them to be: recipient choice, workstation security, Outlook profile
  behavior, and local data retention

For HSE discussion and review, that is the right level of claim to make now.

For wider rollout or formal assurance, the next steps would reasonably include:

1. a clean-machine validation run in a VM or test workstation
2. an explicit threat model
3. a formal deployment checklist and release sign-off process
4. stronger signing and packaging controls
5. external review or certification if required by governance
