# Threat Model

## Purpose

This document describes the active threat model for the current Windows
`printRxer` path.

It is intended to help a technical reviewer answer:

1. what assets the system handles
2. where the trust boundaries are
3. what attacker actions matter most
4. which mitigations are already present
5. which residual risks still remain

## System Summary

`printRxer` is a local workstation bridge from a dedicated Windows print queue
to the local Outlook profile on the same machine.

The custom print-stack path is:

1. capture XPS output through a custom local port monitor
2. stage jobs under `%ProgramData%\printRxer\work`
3. extract text locally
4. render a PDF locally
5. resolve recipients from a local workbook or CSV
6. hand the mail item to Outlook through COM

The default `AgentOnly` install posture installs the managed agent,
configuration, working root, and scheduled task, but not the printer queue,
driver, port, or native Windows port monitor.

## Assets

The main assets are:

- prescription content
- recipient addresses and aliases
- transient XPS, extracted text, and generated PDFs while jobs are active
- job metadata and support logs
- configuration files
- installed printer/driver/port-monitor components
- the local Outlook profile and sending identity

## Trust Boundaries

The main trust boundaries are:

1. the Windows print subsystem
2. the `%ProgramData%\printRxer\work` runtime data tree
3. the application root that contains installed executables and scripts
4. the local recipient data source
5. the Outlook COM boundary
6. the administrator-controlled installation and upgrade path

## Attacker Models

The most relevant attacker models for this project are:

### 1. Another local user on the same workstation

Goal:

- read or alter captured jobs
- tamper with recipient data
- redirect working paths
- hijack installer or spooler-facing paths

### 2. A user with access to the live recipient file

Goal:

- add or alter aliases
- introduce malformed or stale routing data
- create ambiguity that could lead to misdelivery

### 3. A compromised or misconfigured workstation environment

Goal:

- interfere with Outlook COM activation
- alter install-time trust or system binary resolution
- weaken ACLs or local path integrity

### 4. Operator error in normal use

Goal:

- select the wrong recipient
- approve or send a message without enough review

This is not a malicious actor, but it is one of the highest practical safety
risks.

## Key Abuse Cases

### Abuse case 1: Wrong-recipient transmission

Risk:

- prescription content is sent to the wrong address

Mitigations already present:

- curated local recipient search
- the agent does not silently choose a recipient
- jobs without an explicit picker selection do not hand off to Outlook
- review-first modes exist
- direct send can now be disabled in governed configurations

Residual risk:

- a user can still select the wrong recipient manually
- any configuration that permits direct send reduces human review

### Abuse case 2: Tampering with the local working tree

Risk:

- another local user redirects or edits staged jobs or metadata

Mitigations already present:

- application files and runtime data are separated for new installs
- restrictive ACLs under `%ProgramData%\printRxer\work`
- runtime validation rejects broad write access for `Users`,
  `Authenticated Users`, or `Everyone`
- runtime validation rejects reparse points
- installer staging uses secure private directories
- XPS/OXPS jobs must satisfy generous size, page, pixel, timeout, and metadata
  checks before handoff proceeds

Residual risk:

- local administrators remain highly privileged
- a compromised workstation can still undermine local controls

### Abuse case 3: Installer or monitor path hijack

Risk:

- elevated components load or write through attacker-controlled paths

Mitigations already present:

- installer staging directory uses explicit ACLs
- installer staging identifiers use CSPRNG output
- cleanup and staging paths are checked for reparse points
- system binaries are invoked with explicit `System32` paths
- native monitor staging files use `CREATE_NEW`

Residual risk:

- high-privilege print-stack work remains sensitive by nature
- enterprise endpoint controls still matter

### Abuse case 4: Hidden outbound transport

Risk:

- the application sends data to an unknown service

Mitigations already present:

- the active runtime does not contain direct HTTP, Microsoft Graph, or raw SMTP
  send logic
- the active handoff is Outlook COM
- the code path is small enough to inspect directly

Residual risk:

- once Outlook owns the item, Outlook and the mailbox platform may sync or send
  it according to their own policy
- Outlook session compromise or a wrong Outlook profile is a broader endpoint
  and mailbox risk, not a separate printRxer transport path

### Abuse case 4a: Crafted local XPS/OXPS input

Risk:

- a local user or malformed print job creates an extreme document intended to
  hang rendering, exhaust memory, or block later work

Mitigations already present:

- runtime data folders are writable by design but are limited to the runtime
  root
- document input is bounded by maximum bytes, page count, rendered pixels per
  page, and preparation/render timeouts
- missing `metadata.json` after the stability grace period fails the job as an
  untrusted local job marker
- terminal archives are metadata-only where possible

Residual risk:

- the metadata file is a local origin marker, not a cryptographic guarantee
- endpoint controls still matter if the runtime user account itself is abused

### Abuse case 5: Excessive local retention of PHI

Risk:

- sensitive data accumulates in logs and retained job metadata, or remains on
  disk while a job is still active

Mitigations already present:

- working directories are explicit and documented
- terminal-status archive folders are metadata-only by design
- archive retention is configurable
- governed sample config can enable retention by default

Residual risk:

- data still exists locally until removed, especially during active processing
- support, retention, and workstation governance remain operational concerns

## Assumptions

This threat model assumes:

1. the workstation itself is trusted and managed
2. Outlook is already installed and correctly configured
3. the intended runtime user has a valid Outlook profile
4. recipient data is trusted process data managed through a controlled local process
5. installation is performed by an administrator
6. the selected runtime model is explicitly recorded for each pilot machine:
   named-runtime-user for narrow controlled testing, or per-user interactive
   agent with owner-filtered jobs for shared workstations

If those assumptions are not true, the risk profile worsens quickly.

## Shared-Workstation Model

Shared workstation deployment uses a per-user interactive agent model with
owner-filtered staging. The native print monitor records submitting-user
metadata from the Windows print job. Each logged-in user's agent processes only
jobs whose metadata matches that user's Windows identity.

The preferred future model is:

```text
User A logs in -> User A printRxer agent starts -> User A Outlook COM profile
User B logs in -> User B printRxer agent starts -> User B Outlook COM profile
```

Do not address this by introducing SMTP, Microsoft Graph, HTTP relay, or a
machine service that attempts cross-user Outlook automation.

## Out Of Scope

The following are not solved purely inside this repository:

- enterprise certificate issuance and code-signing governance
- HSE deployment approval and change-management process
- DPIA, incident response ownership, and operational RACI
- endpoint platform controls such as WDAC, AppLocker, EDR, or BitLocker

## Practical Conclusion

The active `printRxer` path is narrow enough to model clearly.

Its main risks are not hidden cloud transport risks. They are:

1. wrong-recipient transmission
2. privileged Windows print-stack installation and rollback
3. local PHI retention
4. operational dependence on the interactive Outlook user session
5. local malformed input robustness

That makes the project most suitable for:

- a tightly controlled pilot first, using named-runtime-user mode or
  per-user interactive-agent mode according to the workstation class being
  tested

and only later, if governance and deployment controls mature:

- a broader managed rollout

Shared-workstation rollout still requires representative two-user validation
evidence before broad deployment.
