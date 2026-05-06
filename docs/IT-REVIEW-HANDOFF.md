# IT review handoff

## What printRxer is

printRxer is a local Windows workflow helper for prescription routing. It
captures a local print job, prepares a local PDF, asks the user to choose a
recipient from a curated local list, and hands the message to the local Outlook
profile through Outlook COM.

## What printRxer is not

printRxer is not a national e-prescribing platform, hosted mail service,
remote recipient lookup service, relay, or background server. It does not claim
to remove all wrong-recipient risk. It is a pragmatic controlled-pilot bridge
for the current email-based workflow.

## Active data flow

```text
local print capture
  -> local working folder
  -> managed agent
  -> curated recipient picker
  -> local Outlook COM handoff
```

CustomPrintStack mode adds the local printer queue, driver, port, and native
port monitor used to capture XPS output. AgentOnly mode installs the managed
agent, configuration, working root, and scheduled task without installing the
print queue or native monitor.

## Transport boundary

The active runtime does not include SMTP sending, Microsoft Graph, custom HTTP
upload, a project backend, or a relay service. Recipient data is read from a
local governed CSV/workbook source.

When a user chooses `Send now`, `Review in Outlook`, or another governed mail
mode, printRxer creates or updates a local Outlook item through Outlook COM.
After that handoff, normal Outlook and mailbox policy control any network
syncing or sending.

## Shared-workstation model

For shared workstations, the intended model is `-PerUserInteractiveAgent`.
Each logged-in Windows user runs an interactive agent in that user's own
session and uses that user's Outlook profile. Jobs carry submitting-user
metadata from the print subsystem. The agent processes matching jobs, ignores
jobs owned by another Windows identity, and fails ownerless jobs closed when
`Processing.RequireJobOwnerMatch = true`.

The older named-runtime-user posture remains available only for narrow
controlled testing on a named workstation. Broad shared-workstation rollout
still needs representative two-user validation evidence.

## Final failure-mode evidence

The final failure-mode report is:

```text
tmp\failure-mode-test\failure-mode-report.json
```

That report records `Passed: true` and includes passing checks for:

- ownerless incoming jobs failing closed in owner-match mode
- ownerless staging jobs failing closed in owner-match mode
- jobs belonging to another Windows user being ignored by this agent
- jobs belonging to the current Windows user remaining eligible
- late incoming payloads after a terminal archive failing closed
- missing metadata jobs failing closed
- oversized inputs failing closed before rendering

## Remaining residual risks

- Users can still choose the wrong curated recipient.
- Recipient data needs explicit ownership, review, and correction governance.
- Shared-workstation deployment needs representative two-user validation before
  broad rollout.
- CustomPrintStack pilot deployment needs HSE IT-owned signing, packaging, and
  endpoint controls.
- Outlook profile/session configuration remains an operational dependency.
- Local metadata and support artefacts are payload-minimised, not necessarily
  non-sensitive.

## Recommended pilot posture

Use a tightly controlled pilot with a fixed reviewed commit, documented install
mode, documented runtime-user model, governed recipient data, direct-send
policy decision, install/uninstall evidence, and a rollback route. For shared
workstations, prefer `-PerUserInteractiveAgent` and retain two-user validation
evidence before wider deployment.

## Reviewed commit

```text
906c6564c891ff85fc2391e237ed5a56abb76c37
```
