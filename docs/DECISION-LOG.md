# Decision Log

## Purpose

Use this log to track pilot decisions that need explicit owner, ICT, desktop
engineering, support, or governance input.

The table records current working assumptions so the pilot can keep moving, but
those assumptions are not approvals. Replace `Open` entries only when the named
decision owner has made and recorded a decision.

Recommended status values:

- `Open`
- `Owner decision required`
- `ICT decision required`
- `Governance decision required`
- `Agreed for pilot`
- `Deferred`

## Pilot Decision Table

| Decision area | Current status | Current working assumption | Decision required from | Notes / rationale | Date decided | Final decision |
| --- | --- | --- | --- | --- | --- | --- |
| Pilot owner | Open | A named clinical or informatics owner is required before live pilot use. | Project owner / clinical leadership | The pilot proposal says no live clinical use should begin until harmless validation has been completed and reviewed with the pilot owner. | | |
| Pilot sites / devices / users | Open | Start with a small number of controlled Windows pilot machines or VMs. | Pilot owner, ICT, desktop engineering | Scope should remain small until clean-machine validation and support process are proven. | | |
| Allowed send mode | Owner decision required | Prefer `Send now` from the curated picker for routine use; permit `Review in Outlook` for inspection. | Pilot owner / governance | Direct send avoids exposing routine users to Outlook's free-text `To:` field after curated selection, while preserving an inspection path where needed. | | |
| Approved test recipient or mailbox | Open | Use harmless test content and an approved test recipient or mailbox for validation. | Pilot owner / mailbox owner / ICT | Validation should not use live patient data. The validation matrix treats `Send now` as the preferred routine path and `Review in Outlook` as the inspection path. | | |
| Recipient file owner and update cadence | Open | One current approved recipient CSV or workbook should be placed under `%ProgramData%\printRxer\data\recipients`. | Recipient data owner / pilot owner | The default preferred filename prefix is `HM Recipients List`; validation should run after each refresh. | | |
| Support owner and escalation path | Open | A named support owner and escalation route are needed for pilot hours. | Pilot owner / support lead / ICT | The operations runbook defines triage steps, but not ownership or response times. | | |
| PHI support-bundle rules | Governance decision required | Routine support should collect log lines and job metadata first; PDFs, extracted text, and Outlook content should be avoided unless necessary. | Governance / pilot owner / support lead | `%ProgramData%\printRxer` artifacts may contain patient-identifiable or clinical information. | | |
| Archive retention | Owner decision required | Archive pruning is configurable; production sample currently sets `Processing.ArchiveRetentionDays` to `30`. | Pilot owner / governance / ICT | Retention must balance supportability, disk usage, and PHI minimization. | | |
| Log retention / rotation | Open | The main agent log is line-oriented text; a formal log retention and rotation policy is not yet defined. | ICT / support lead / governance | The operations runbook lists this as an observability and retention gap. | | |
| Enterprise packaging route | ICT decision required | Use a clean signed installer or staged deployment bundle; final endpoint-management wrapper is not yet chosen. | ICT / desktop engineering | Candidate tools include Intune, Configuration Manager, or another endpoint management platform. | | |
| Enterprise detection rule | ICT decision required | Candidate detection checks include queue, port, driver, scheduled task, monitor DLL, registry monitor key, and `%ProgramData%\printRxer`. | ICT / desktop engineering | Packaging spec lists candidate detection markers; final rule should also check expected retained install tree or release identity. | | |
| Signing / trust path | ICT decision required | Test signing is enough for local validation; broader pilot needs an organizationally trusted signing and trust-distribution path. | ICT / security / desktop engineering | The repo does not claim a final enterprise signing route. | | |
| Rollback method | Owner decision required | Keep the previous approved package available; VM snapshots are preferred for VM-based testing. | Pilot owner / ICT / desktop engineering | Rollback can use uninstall/reinstall, previous package reinstall, VM snapshot, or a defined combination. | | |

## Notes For Maintainers

- Do not use this log to record informal guesses as final decisions.
- Keep final decisions short and specific enough to test against the release
  checklist and validation matrix.
- If a decision changes after pilot start, add the new decision date and a short
  rationale rather than silently rewriting history.
