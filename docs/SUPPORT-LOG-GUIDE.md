# Support Log Guide

## Purpose

This guide explains the main operational log and metadata files for the active
Windows `printRxer` path.

It is written for support and review use, not for end users. For the broader
pilot triage workflow, restart guidance, and PHI handling rules, see
[OPERATIONS-RUNBOOK.md](OPERATIONS-RUNBOOK.md).

## Main locations

### Agent log

Primary text log:

`%ProgramData%\printRxer\work\logs\printrxer-agent.log`

The agent rotates this log locally before appending when the active file is
over its configured size cap. Default rotation keeps:

- `printrxer-agent.log`
- `printrxer-agent.1.log`
- `printrxer-agent.2.log`
- `printrxer-agent.3.log`
- `printrxer-agent.4.log`
- `printrxer-agent.5.log`

Format:

`yyyy-MM-dd HH:mm:ss [LEVEL] message`

Typical levels:

- `INFO`
- `WARN`
- `ERROR`

### Per-job metadata

Each processed job directory includes:

`metadata.json`

This is the most useful place to inspect what happened to a specific job.

Typical archive paths:

- `%ProgramData%\printRxer\work\archive\drafts`
- `%ProgramData%\printRxer\work\archive\sent`
- `%ProgramData%\printRxer\work\archive\unmatched`
- `%ProgramData%\printRxer\work\archive\failed`

## What the agent log is good for

Use `printrxer-agent.log` to answer:

1. did the worker start
2. were recipients loaded
3. was a job recovered after downtime
4. did a job fail, warn, or complete
5. did archive pruning run
6. did queue cleanup fail

## What `metadata.json` is good for

Use per-job metadata to answer:

1. whether the picker was required
2. which recipient was selected
3. whether the picker was required and whether it was cancelled
4. whether a job was recovered after downtime
5. whether the result was picker-required, displayed, unmatched, or failed
6. which Windows user submitted the print job when job-owner metadata is present

## Important sensitivity note

Support bundles are payload-minimised, not necessarily non-sensitive.

By default they should exclude prescription PDFs, XPS spool payloads, full
archive folders, Outlook messages, and the full recipient workbook/CSV.

They may still contain operational metadata such as job IDs, timestamps,
selected recipient names/emails, validation summaries, error details, machine
state, and log excerpts.

Recipient names/emails are generally public facility or process data and are
not PHI by themselves. However, support artefacts should still be reviewed
before sharing because metadata may become sensitive when combined with
patient/job context or incident details.

These support artefacts can contain sensitive information, including:

- recipient addresses
- Outlook result status

Treat support bundles and copied logs as potentially sensitive clinical data.

## Recommended support workflow

1. identify the affected time window
2. generate a support bundle when evidence needs to be shared:

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerSupportBundle.ps1
   ```

3. inspect `printrxer-agent.log`
4. find the matching job folder under `archive`
5. inspect that job's `metadata.json`
6. if more context is required, inspect Outlook or the source prescribing
   system rather than looking for archived bridge payload files

The support bundle excludes prescription PDFs, XPS payloads, archive payloads,
Outlook messages, and the full recipient workbook/CSV by default.

For reviewer-grade local failure evidence, run:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerFailureModes.ps1
```

This creates isolated temp fixtures and verifies selected failure paths without
using live prescription content.

For recipient-list ownership or freshness questions, generate:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerRecipientGovernanceReport.ps1
```

This records file identity, hash, freshness, configured columns, row counts, and
quality counts without copying the full recipient workbook.

## Example questions and where to look

### "Why did this not send?"

Check:

- `printrxer-agent.log`
- `archive\failed\<job>\metadata.json`
- `archive\unmatched\<job>\metadata.json`
- `archive\drafts\<job>\metadata.json`

### "Why did this remain in unmatched?"

Check:

- `Status`
- `SelectionWindowRequired`
- `ManualSelectionEmail`
- `ManualReviewError`
- `PayloadDisposition`

### "Was this recovered after a crash or restart?"

Check:

- `RecoveryReviewRequired`
- `RecoveryReason`

### "Which address was actually used?"

Check:

- `ActualRecipient`
- `ManualSelectionEmail`

## Current limitations

- logs are line-oriented text, not a full SIEM-oriented event stream
- per-job metadata is more structured than the main agent log
- terminal-status archive folders are metadata-only, so payload-level forensic
  review is not available from `printRxer` after the fact
- support teams should avoid collecting more archived PHI than needed for the
  case at hand
