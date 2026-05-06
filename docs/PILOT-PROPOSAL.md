# Pilot Proposal

## Purpose

This proposal describes a controlled pilot of `printRxer`, a local Windows
print-to-Outlook bridge for the MN-CMS prescription workflow on HSE computers.
It is a pragmatic interim aid for routing prescriptions to the correct pharmacy
email address, not a full e-prescribing platform.

The proposal is intended for mixed clinical, informatics, ICT, desktop
engineering, and governance review. It does not claim formal assurance,
certification, or approval. It sets out what would be piloted, what would not be
introduced, and which decisions still need explicit owner or governance input.

## Problem Being Addressed

The current workflow needs a practical way to move a prescription printout from
the clinical system into an existing Outlook / Healthmail workflow without
requiring prescribers to hunt manually for pharmacy email addresses.

The pilot goal is to reduce manual handling while preserving a visible user
review point:

- the user prints the prescription to a dedicated local queue
- the workstation creates a PDF locally
- the user chooses the intended pharmacy from the curated Healthmail recipient list
- Outlook handles final message delivery through the existing mailbox profile

The pilot is not intended to create a new mail platform or central document
service.

## Proposed Pilot Scope

Recommended initial scope:

- a small number of controlled Windows pilot machines or VMs
- one approved installer or deployment bundle per pilot candidate
- one approved recipient file supplied through the normal owner process
- harmless test prints before any live clinical use
- explicit validation using [PILOT-VALIDATION-MATRIX.md](PILOT-VALIDATION-MATRIX.md)
- support triage using [OPERATIONS-RUNBOOK.md](OPERATIONS-RUNBOOK.md)

Out of scope for the first pilot:

- broad enterprise rollout
- remote or unattended server-side processing
- automatic recipient selection without the foreground picker
- claims that the tool eliminates all wrong-recipient risk
- custom SMTP, Microsoft Graph, relay, or backend mail transport
- formal claims of medical device approval, independent penetration testing, or
  full production readiness

## Active Runtime Boundary

The custom print-stack runtime path remains local-first:

`print queue -> native port monitor -> XPS on disk -> managed agent -> local Outlook COM handoff`

Before Outlook is invoked, the workstation:

- captures the print job locally
- extracts text from the XPS package locally
- renders an image-based PDF locally
- loads recipient data from a local CSV or Excel workbook
- presents a foreground picker where the user searches and chooses from the curated list

After the user makes a picker selection, `printRxer` creates an Outlook mail
item through local Outlook COM. Outlook and the configured mailbox environment
then own delivery, synchronization, transport encryption, and mailbox audit
behavior.

The active runtime does not include a project-operated backend, raw SMTP
sender, Microsoft Graph sender, hosted API, remote recipient lookup, or separate
database.

The default installation posture is `AgentOnly`. It installs the managed agent,
configuration, working root, and scheduled task, but it does not install the
printer queue, driver, port, or native Windows port monitor. The print-capture
workflow requires explicit `CustomPrintStack` approval.

## Machine Changes / Install Footprint

The default pilot package installs a local agent and scheduled task:

- scheduled task: `PrintRxer Agent`
- retained install tree under `%ProgramData%\printRxer\installed\stage-<random>`
  for self-contained installer deployments
- working data under `%ProgramData%\printRxer`

If `CustomPrintStack` is explicitly approved, the package also installs:

- printer queue: `printRxer`
- printer port: `printrx:`
- port monitor: `PrintRxer Port Monitor`
- port monitor DLL: `C:\Windows\System32\PrintRxerPortMonitor.dll`
- printer driver: `PrintRxer XPS Driver`

Installation requires local administrator rights. Day-to-day operation depends
on the configured runtime Windows user having an interactive Outlook profile.

For desktop engineering detail, see [PACKAGING-SPEC.md](PACKAGING-SPEC.md).

## Shared-Workstation Model

For shared HSE workstations, the pilot should use the per-user interactive-agent
posture. The application remains machine-wide, but each logged-in user gets an
agent in that user's own Windows session and Outlook handoff uses that user's
Outlook profile.

The custom print stack records submitting-user metadata from the Windows print
job. Each per-user agent processes only jobs matching its own Windows identity.

Shared-workstation pilot model:

- machine-wide application install
- per-user interactive agent
- per-user Outlook handoff
- owner-filtered jobs
- no cross-user Outlook automation

The named-runtime-user model remains available for narrow developer or
single-user testing, but it is not the preferred model for HSE shared
workstations.

## Data Handling And PHI Considerations

Sensitive material can exist locally under `%ProgramData%\printRxer`, including:

- captured XPS jobs while processing
- generated PDFs while processing
- extracted text files while processing
- per-job `metadata.json`
- operational logs
- local recipient files

The pilot should assume these artifacts may contain patient-identifiable or
clinical information.

Recommended controls before pilot use:

- use encrypted, managed Windows devices
- restrict sign-in to intended users
- keep Outlook configured for the intended mailbox/profile
- keep only the current approved recipient file in the recipient folder
- avoid collecting in-flight payload files or Outlook message content for
  routine support evidence
- agree retention, support-bundle, and data-removal rules before wider use

## User Workflow Summary

1. User signs or prints the prescription from the clinical system.
2. User chooses the local `printRxer` printer.
3. The workstation captures the XPS job and creates a PDF locally.
4. A foreground picker opens before Outlook.
5. User chooses a recipient from the curated Healthmail list.
6. User reviews the PDF filename, subject, and body text.
7. User normally chooses `Send now`, with `Review in Outlook` available when
   inspection is needed, or `Cancel` if the job should not proceed.
8. Outlook is invoked only after a curated recipient is selected.
9. The job is archived locally as a metadata-only `drafts`, `sent`,
   `unmatched`, or `failed` record.

Recommended first-pilot posture:

- validate `Send now` from the curated picker as the preferred routine path
- validate `Review in Outlook` as the permitted inspection path
- use harmless test content for validation and training

## Safety Controls

Current controls in the repo include:

- no custom mail backend, relay, raw SMTP sender, or Microsoft Graph sender in
  the active runtime
- curated recipient picker required before Outlook handoff
- no free-form recipient entry in the active picker
- explicit curated-recipient selection required before Outlook handoff
- medication names excluded from the default message body and subject template
- package guidance to exclude live workstation config and live recipient data
  from clean pilot artifacts
- hardened `%ProgramData%\printRxer` ACL intent
- startup validation of protected working paths
- local archive folders for drafts, sent jobs, unmatched jobs, and failures
- built-in self-test and recipient-validation commands
- per-user interactive-agent support with job-owner matching for shared
  workstations
- pilot validation matrix and operations runbook for controlled rollout

These controls reduce risk but do not remove the need for clinical user review,
normal workstation security, Outlook governance, and support discipline.

## Support Model

Pilot support should use:

- [OPERATIONS-RUNBOOK.md](OPERATIONS-RUNBOOK.md) for incident triage
- [SUPPORT-LOG-GUIDE.md](SUPPORT-LOG-GUIDE.md) for log and metadata locations
- [PILOT-VALIDATION-MATRIX.md](PILOT-VALIDATION-MATRIX.md) for pilot evidence
- [RELEASE-CHECKLIST.md](RELEASE-CHECKLIST.md) before handing artifacts to
  testers or partners

Routine support evidence should start with:

- affected workstation and Windows user
- approximate print time
- install artifact name
- self-test and recipient-validation summaries
- relevant `printrxer-agent.log` lines
- the affected job's `metadata.json`, if needed

Because terminal archive folders are metadata-only, payload-level inspection is
only possible while a job is still active. Routine support should rely on logs,
metadata, Outlook evidence, and the source prescribing system instead.

## Known Limitations

- This is not a broad enterprise rollout proposal.
- The generated PDF is image-based rather than fully text-native.
- Outlook delivery state after handoff is governed by Outlook and mailbox
  configuration, not by `printRxer`.
- The main agent log is line-oriented text rather than a central telemetry
  stream.
- Archive pruning is configurable, but final retention and log rotation policy
  still need agreement.
- Enterprise deployment detection and remediation rules are documented as
  candidates, not final ICT policy.
- The repository does not currently claim independent certification, formal
  penetration testing, medical device approval, or zero-risk operation.

## Decisions Still Required

Before wider circulation or live pilot use, confirm:

- pilot owner and approving governance route
- pilot sites, users, devices, and duration
- whether routine `Send now` from the picker is approved for pilot use, and
  when `Review in Outlook` should be used for inspection
- approved test recipient or mailbox for validation
- recipient-file owner, refresh cadence, and approval process
- support owner, escalation path, and response expectations
- PHI support-bundle rules, including who may approve inspection of active
  in-flight payload files or Outlook content when strictly necessary
- archive retention, log retention, and data-removal policy
- enterprise packaging tool, command wrapper, and final detection rule
- code-signing trust path for pilot and any later rollout
- rollback method: VM snapshot, uninstall/reinstall, previous package, or a
  defined combination

Track these decisions in [DECISION-LOG.md](DECISION-LOG.md) so they do not
remain scattered across proposal, validation, packaging, and support notes.

## Recommendation

Proceed only as a controlled pilot candidate, not as broad production rollout.

No live clinical use should begin until harmless test validation has been
completed and reviewed with the pilot owner.

The strongest next step is to package a clean candidate, validate it on a clean
VM or spare workstation using [PILOT-VALIDATION-MATRIX.md](PILOT-VALIDATION-MATRIX.md),
and review the recorded evidence with the pilot owner, ICT, and governance
stakeholders before any live clinical use.
