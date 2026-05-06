# Changelog

All notable changes to `printRxer` are recorded here.

This project follows the structure of [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and uses date-based pilot release notes until a formal versioning scheme is adopted.

## [Unreleased]

### Added

- Added a matching self-contained installer uninstall entry point via
  `--uninstall`, with plan-only and data-removal pass-through options.
- Added uninstall dry-run planning, structured uninstall reports, and an uninstall-state verifier script for rollback evidence.
- Added explicit `-RemoveRecipients` opt-in for uninstall paths that remove local data.
- Added structured install reports and an installed-state verifier script for install/upgrade evidence.
- Added release-manifest verification for package hashes, required bundle files, and accidental live config or recipient inclusion.
- Added an explicitly labelled non-distribution audit bundle mode for package-composition checks when driver signing is unavailable.
- Added installer extract-only verification for self-contained installer candidates.
- Added non-distribution audit-installer generation for extract-only package evidence when driver signing is unavailable.
- Added a local release-gate script that runs non-destructive build, validation, packaging, and documentation checks with one JSON summary.
- Added a redaction-first support bundle generator for pilot incident evidence collection.
- Added a recipient governance report for safe pharmacy-list freshness, hash, and quality evidence.
- Added PR #22 security hardening: separated new-install runtime data under `work`, bounded XPS/PDF preparation, metadata gating, and clearer security documentation.
- Added install preflight and focused failure-mode harness scripts for reviewer-friendly local evidence.
- Added HSE pilot handoff documentation for the named-runtime-user limitation, future shared-workstation direction, and reviewer readiness evidence.
- Added explicit per-user interactive shared-workstation install support with owner-filtered job processing and same-session Outlook handoff.
- Added the current-main hardening plan from PR #21 as the active security roadmap.
- Added a clinical workflow justification document explaining the interim pharmacy-routing rationale, residual risks, and governance needs.
- Added a live picker stress test for harmless sequential, burst, and interrupted-agent print flows.
- Added a pilot release checklist for build, signing, packaging, clean install, tests, uninstall, reinstall, and rollback verification.
- Added centralized release artifact naming helpers for installer and deployment bundle scripts.
- Added a desktop-engineering packaging spec covering install footprint, detection markers, upgrade, rollback, and support locations.
- Added an operations runbook for pilot support triage, PHI handling, recipient-file maintenance, restart, and recovery.
- Added a pilot validation matrix for machine-level install, workflow, recovery, rollback, and PHI-aware evidence sign-off.
- Added a pilot proposal for mixed clinical, ICT, desktop engineering, and governance review.
- Added a decision log for open pilot scope, support, PHI, packaging, signing, retention, and rollback decisions.
- Added a configuration guide covering recommended live defaults, template tokens, and the mail fields that should normally stay blank.

### Changed

- Fixed the self-contained installer PowerShell launch path by using Windows
  command-line quoting for the `-File` argument, and tightened packaging checks
  so the hidden scheduled-task launcher is included and verified.
- Preserve the Print Spooler prior running/stopped state during port-monitor uninstall instead of always leaving it running.
- Updated the native port monitor to write submitting-user metadata at job start so per-user agents can present the picker only for the current user's jobs.
- Made `Send now` the preferred/default picker action when direct send is enabled, while preserving `Review in Outlook` for inspection.
- Hardened early-picker failure handling so metadata-only or never-committed print jobs fail closed, archive metadata, and clear the Windows queue instead of repeatedly re-opening the picker.
- Prevent the hidden scheduled-task launcher from starting duplicate agent processes when the installed agent is already running.
- Defer recipient-cache loading until after the runtime lock is acquired, reducing work done by duplicate/blocked agent starts.
- Stop creating a five-minute scheduled-task repetition trigger for new agent installs; logon startup plus the agent recycle path now keeps the runtime active without repeated launcher churn.
- Close the preparing picker and fail closed when a staged print job never produces an XPS/OXPS payload, preventing an indefinite green progress window.
- Archive and clear jobs from `processing` if early preparation fails after the staged payload has already committed.
- Resolve the picker MN-CMS brand image from the configured data root instead of the runtime work root.
- Throttle repeated owner-mismatch log entries when per-user agents ignore jobs belonging to another Windows user.
- Preserve recipient data during uninstall data removal unless explicitly requested.
- Log and report direct-send posture in watch/process startup and self-test, and count staged `spool` jobs when deciding whether pending work blocks recycle.
- Updated release and support docs to resolve installed agent/config paths from the scheduled-task working directory used by the windowless watchdog launcher.
- Tightened README, architecture, safety, pilot, runbook, and sample-recipient wording around pharmacy prescription routing on HSE computers.
- Aligned release documentation around the generated installer, deployment bundle, manifest, checksum, and install-note artifact names.
- Open the recipient picker after text extraction while PDF rendering continues in the background, with Outlook action buttons enabled only after the attachment is ready.
- Recover processing jobs from a previous worker session immediately after agent restart instead of waiting for the general stale-job threshold.
- Simplified recipient selection to stable curated-list search with explicit user selection, removing printed-content recipient ordering.
- Bound repeated picker memory growth by releasing WPF picker content after close and running periodic post-picker cleanup.
- Preserve visible recipient rows at the picker minimum size by reducing the email message editor height.
- Keep picker action buttons anchored in a bottom row when the window is resized.
- Make the selected-recipient, subject, attachment, and email message editor area scrollable below the recipient list.
- Add a draggable splitter so the recipient list and lower message details area can be resized.
- Let the email message editor auto-size inside the scrollable details area so default message text is not clipped.
- Set the live config to the production-style archive retention and reduced-console defaults.
- Fail closed when `SendUsingAccountSmtp` is configured but the exact Outlook account is missing, and surface that in self-test.
- Close the recipient picker after 3 minutes of inactivity, record timeout metadata, and archive the job for follow-up instead of leaving the window open indefinitely.
- Delete XPS, extracted text, and PDF working files after terminal job handling, and retain metadata-only archive records instead of payload copies.
- Show an explicit `printRxer waiting` notification when the recipient picker opens, and a reminder notification when extra jobs queue behind an already-open picker.
- Keep the recipient picker window topmost so it stays in front of ordinary desktop windows until the user responds.
- Simplified picker window activation to default WPF behavior, place the picker inside the left 75% of the primary screen when space allows, added a local guard so picker UI faults cannot terminate the watcher, and strengthened watch-mode liveness coverage around repeated picker timeout handling.
- Reduced the picker’s default recipient-list height to about 4.5 visible rows so the list reads as expandable without changing the rest of the layout.
- Removed the initial picker-open desktop toast and collect WPF dialog resources after each picker closes to reduce desktop quota pressure during repeated print sessions.
- Put keyboard focus back into the picker search field after render so users can type a recipient immediately.
- Name picker edit fields for UI Automation and target the recipient search field explicitly during initial focus.
- Requeue jobs and recycle the live agent when picker UI resources are exhausted instead of silently archiving the job as unmatched.
- Foreground the picker window itself before focusing recipient search, and defer agent recycle while a picker or pending job is still active.
- Make installer default to agent-only mode; native monitor, driver, queue, and default-printer changes now require explicit opt-in.
- Add a working-root runtime lock and stricter XPS readiness probing so repeated/slow browser print jobs are not processed by duplicate agents or before the payload is readable.
- Open the existing recipient picker while prescription details and PDF rendering continue in the background, keeping send/review actions disabled until the attachment is ready.
- Surface the picker from the native monitor staging directory so slow Chrome print jobs show the familiar recipient window while Windows is still committing the XPS payload.
- Fail closed late incoming payloads when their job id already has terminal archived metadata, preventing abandoned early-picker jobs from reopening or processing twice.
- Keep the preparing picker topmost until prescription details are ready so Chrome's print UI cannot silently hide the active recipient window.
- Show an indeterminate progress bar with blank read-only message fields while long documents are still preparing, while keeping recipient search/select active.
- Start the picker close countdown when the window opens and do not extend it for keyboard, mouse, or programmatic foreground activity.
- Reduced duplicated install instructions by making quick-start docs point to the deployment guide and release checklist.
- Simplified `README.md` into the single front door and removed duplicated orientation/process notes from the enduring documentation set.
- Trimmed remaining quick-install and second-machine duplication, and included the enduring reviewer/install documents in staged deployment bundles.

### Removed

- Removed the recipient-ranking brief from enduring docs.
- Removed recipient ranking, suggestion boosting, auto-match metadata, and forced-review diagnostics from the active runtime.

## [2026-04-15] - Pilot release discipline baseline

### Added

- Adopted this changelog as the top-level release history entry point.

### Notes

- Earlier development history is available in git commit history. This changelog starts at the pilot release-discipline baseline rather than reconstructing every prototype and refactor step.
