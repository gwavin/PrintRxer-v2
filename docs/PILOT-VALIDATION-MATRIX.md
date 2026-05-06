# Pilot Validation Matrix

## Purpose

Use this matrix to validate a small centrally managed `printRxer` pilot before
and during controlled rollout.

This is not a substitute for the release checklist. The release checklist gates
build, signing, packaging, and release candidate creation. This matrix records
pilot-machine execution evidence.

## How To Use This Matrix

1. Record the release artifact name, branch, commit, machine, tester, and date.
2. Run the scenarios in the recommended minimum order where practical.
3. Use harmless non-clinical print content for validation.
4. Retain only the evidence listed in the matrix unless an incident requires
   deeper inspection.
5. Record `Pass`, `Fail`, `Blocked`, or `Not run` in the sign-off field.

Recommended minimum order:

- PV-01 through PV-07 before any owner-confirmation or disruption scenarios
- PV-08 through PV-10 for picker and review-path behaviour
- PV-11 only if the pilot owner explicitly approves direct send for pilot scope
- PV-13, PV-15, PV-16, and PV-17 in a controlled test environment with harmless content only

Pilot record fields:

| Field | Value |
| --- | --- |
| Release artifact | |
| Git branch / commit | |
| Pilot machine or VM | |
| Runtime Windows user | |
| Outlook profile confirmed by | |
| Install mode: AgentOnly or CustomPrintStack | |
| Runtime user model: named user or PerUserInteractiveAgent | |
| Recipient file name and date | |
| Tester / date | |
| Approver / date | |

## Standard Commands

Resolve the installed agent and config from the scheduled task:

```powershell
$action = (Get-ScheduledTask -TaskName 'PrintRxer Agent').Actions[0]
$installRoot = $action.WorkingDirectory
$agentExe = Join-Path $installRoot 'bin\PrintRxer.Agent.exe'
$configPath = Join-Path $installRoot 'config\printrxer.settings.json'
```

Run installed self-test and recipient validation:

```powershell
& $agentExe self-test --config $configPath --output 'C:\ProgramData\printRxer\work\logs\self-test.txt'
& $agentExe validate-recipients `
  --config $configPath `
  --max-age-days 30 `
  --output 'C:\ProgramData\printRxer\work\logs\recipient-validation.txt'
```

Inspect task and recent agent log state:

```powershell
Get-ScheduledTask -TaskName 'PrintRxer Agent' | Format-List TaskName,State
Get-ScheduledTaskInfo -TaskName 'PrintRxer Agent' | Format-List LastRunTime,LastTaskResult,NextRunTime
Get-Content 'C:\ProgramData\printRxer\work\logs\printrxer-agent.log' -Tail 60
```

When `CustomPrintStack` is explicitly approved, also inspect:

```powershell
Get-Printer -Name 'printRxer' | Format-List Name,DriverName,PortName
Get-PrinterPort -Name 'printrx:' | Format-List Name,PortMonitor,Description
```

## Validation Matrix

| ID | Scenario | Owner / role | Prerequisite or setup | Action to perform | Expected result | Evidence to retain | PHI-handling note | Sign-off |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| PV-01 | Clean agent-only install on pilot machine or VM | Desktop engineer | Clean Windows 10/11 VM or pilot workstation; Outlook installed and signed in; approved installer or bundle available | Run the approved installer as administrator, or run `tools\Install-PrintRxer.ps1 -UsePrebuiltArtifacts -RegisterScheduledTask -ConfigTemplate Production` from the staged bundle | Install completes without manual code changes; scheduled task and `%ProgramData%\printRxer\work` runtime tree exist; no `printRxer` queue, `printrx:` port, native monitor, or driver is installed by default | Artifact name, install command, install log summary, screenshot or transcript showing task present and print stack absent | Do not include patient documents in install evidence | |
| PV-01A | Custom print stack opt-in install | Desktop engineer | PV-01 complete; explicit approval recorded for custom print stack | Run `tools\Install-PrintRxer.ps1 -UsePrebuiltArtifacts -RegisterScheduledTask -InstallMode CustomPrintStack -ConfigTemplate Production`; add `-SetAsDefault` only if separately approved | `printRxer` queue, `printrx:` port, native monitor, driver, agent, scheduled task, and `%ProgramData%\printRxer\work` runtime tree exist; default printer changes only if explicitly requested | Install command, approval note, transcript showing whether `-SetAsDefault` was used | Do not run on a live workstation before clean-VM evidence is captured | |
| PV-02 | Printer queue present and correct | Desktop engineer | PV-01A completed | Run `Get-Printer -Name 'printRxer'` and `Get-PrinterPort -Name 'printrx:'` | Queue uses `PrintRxer XPS Driver` and port `printrx:`; port monitor is the printRxer monitor | Command output or screenshot with queue, driver, and port | No PHI expected | |
| PV-03 | Scheduled task points to expected agent/config | Desktop engineer | PV-01 completed | Resolve `$action`, `$agentExe`, and `$configPath` from the standard command block | Task is named `PrintRxer Agent`; action points to the retained installed agent tree and intended config path | Command output with executable and arguments | No PHI expected | |
| PV-04 | Self-test from installed path | Desktop engineer or support analyst | PV-03 completed; intended recipient file copied to `%ProgramData%\printRxer\data\recipients` | Run installed `self-test` with `$agentExe` and `$configPath` | Configuration, working paths, path security, recipient data, processing limits, print spooler, queue, Outlook COM registration, and Outlook COM activation pass or produce understood warnings | `C:\ProgramData\printRxer\work\logs\self-test.txt` summary and pass/warn/fail count | Self-test may name recipient source; do not attach recipient workbook | |
| PV-04A | Shared workstation per-user handoff | Desktop engineer and pilot tester | Candidate installed with `-PerUserInteractiveAgent`; two named Windows users available; Outlook opened once for each user | User A logs in and confirms agent/self-test; User A logs out; User B logs in moments later and confirms agent/self-test | Agent starts in each user's session; Outlook COM activation is for the logged-in user's profile; `Processing.RequireJobOwnerMatch` is true | Self-test summaries for both users, scheduled task evidence, config excerpt showing owner matching | Do not use live patient data | |
| PV-05 | Recipient validation after recipient-file refresh | Recipient file owner and support analyst | Current approved recipient file placed under `%ProgramData%\printRxer\data\recipients` | Run installed `validate-recipients --max-age-days 30` | Active recipient count is plausible; invalid emails, duplicates, stale data, or warnings are reviewed before pilot use | `recipient-validation.txt` summary, source filename/date, decision on warnings | Recipient files can contain sensitive contact data; retain summary rather than full workbook unless needed | |
| PV-06 | Harmless print capture | Pilot tester | PV-01A through PV-05 complete; harmless non-clinical document ready | Print harmless content to `printRxer` | Job leaves queue; XPS/PDF processing begins locally; no custom SMTP, Graph, relay, or backend path is introduced | Print time, queue observation, relevant `printrxer-agent.log` lines | Use non-clinical content only | |
| PV-07 | Picker appears before Outlook | Pilot tester | PV-06 in progress; Outlook profile available | Observe the workflow after printing | Foreground picker appears before Outlook; user does not have to hunt for the picker; Outlook item is not created until a curated recipient is chosen | Tester note or screenshot that excludes patient/message content | Avoid screenshots containing prescription content | |
| PV-08 | Unmatched-recipient path | Support analyst | Use harmless content and either cancel the picker or use archive-mode validation | Process the job and do not force a free-form address | Job requires picker selection; if no curated recipient is selected, job archives to `archive\unmatched`; no silent send occurs | `metadata.json` fields such as `Status` and `SelectionWindowRequired`, plus relevant log lines | Metadata can include recipient details; collect only the affected job metadata | |
| PV-09 | Picker cancelled path | Pilot tester | Picker visible for a harmless test job | Click `Cancel` in the picker | No Outlook send occurs; job archives for follow-up rather than silent delivery | Archive path under `archive\unmatched`, relevant log line, `metadata.json` status | Terminal archive folders are metadata-only; avoid collecting Outlook content unless needed | |
| PV-10 | Review in Outlook inspection path | Pilot tester | Harmless test job; curated test recipient available | In picker, select the curated test recipient and click `Review in Outlook` | Outlook review window opens with expected recipient, subject, body fields, and PDF attachment; tester can cancel/delete the draft | Tester note, non-sensitive screenshot if needed, `metadata.json` showing `ManualSelectionAction` = `ReviewInOutlook` | Do not send the draft unless explicitly part of the test plan | |
| PV-11 | Preferred Send now path | Pilot owner and tester | Harmless test recipient is approved; `AllowDirectSend` remains enabled | In picker, select the curated test recipient and click `Send now` | Outlook is asked to send the message after curated selection without exposing routine users to the Outlook free-text `To:` field; job archives under `archive\sent` when Outlook reports `Sent` | Test recipient, timestamp, `metadata.json` showing `ManualSelectionAction` = `SendNow` and `Status` = `Sent` | Use harmless content and an approved test recipient only; do not use live patient data | |
| PV-12 | Archive and metadata evidence present | Support analyst | At least one harmless processed job exists | Locate the corresponding folder under `%ProgramData%\printRxer\work\archive\<status>\<job>` | Folder contains `metadata.json` only; `ArchiveContents` indicates `MetadataOnly` and `PayloadRetained` is `false` | `metadata.json` only | Terminal archive folders are metadata-only by design | |
| PV-13 | Restart recovery after interruption | Desktop engineer and support analyst | Harmless test job available; pilot owner accepts controlled interruption test | Stop/restart the agent using `tools\Restart-PrintRxerAgent.ps1` or scheduled-task recovery steps, then process another harmless job | Agent restarts; recent log shows worker startup; interrupted stale jobs, if any, are recovered back to incoming and still require picker review | Restart command output, scheduled task info, relevant log lines, affected `metadata.json` if a job was recovered | Do not create interruption tests with live patient documents | |
| PV-14 | Support triage evidence collection stays PHI-aware | Support analyst | Use an already processed harmless job or a real incident reviewed under local policy | Follow `docs\OPERATIONS-RUNBOOK.md`: collect log lines and metadata first; avoid payload capture unless the incident is still active and there is explicit approval | Evidence retained is proportionate; any PHI-bearing payload inspection is justified and recorded | Evidence list, reason for any in-flight payload inspection, approver if required | Explicitly record when payload files or Outlook content were not collected | |
| PV-15 | Uninstall | Desktop engineer | Pilot package installed; rollback or reinstall plan ready | Run `tools\Uninstall-PrintRxer.ps1` from an elevated PowerShell window | Scheduled task and running agent process are removed; CustomPrintStack components are removed if they were installed; `%ProgramData%\printRxer` remains unless `-RemoveData` was intentionally used | Uninstall command/log summary; scheduled task absence checks; printer absence checks if CustomPrintStack was installed | Retained `%ProgramData%` may contain PHI; do not remove or copy casually | |
| PV-16 | Reinstall | Desktop engineer | PV-15 completed; same approved package still available | Reinstall the same release candidate, then rerun PV-03 through PV-05; rerun PV-02 and PV-06 only when CustomPrintStack is in scope | Install is repeatable without undocumented manual cleanup; core checks still pass | Install log summary, task/self-test outputs, queue output when CustomPrintStack is in scope | Same PHI rules as clean install and print capture | |
| PV-17 | Rollback to prior approved package | Desktop engineer and pilot owner | Previous approved package or VM snapshot is available | Uninstall current candidate or restore snapshot; reinstall previous approved package; rerun self-test and harmless print test | Previous package installs cleanly; no duplicate printer, duplicate task, or broken `printrx:` port remains | Previous artifact name, rollback steps, self-test summary, harmless print result | Record retained `%ProgramData%` handling decision before rollback | |

## Pass / Fail Guidance

- `Pass`: expected result achieved and evidence retained.
- `Fail`: expected result not achieved; open an issue or support record and
  attach only proportionate evidence.
- `Blocked`: prerequisite missing, such as no clean VM, no approved recipient
  file, or no approved test mailbox.
- `Not run`: intentionally skipped with owner approval and reason recorded.

## Scenarios Needing Owner Confirmation

- Whether routine `Send now` from the picker is approved for the first pilot
  validation run.
- Which harmless recipient or mailbox may be used for `Send now` validation.
- Who can approve capture of active in-flight payload files or Outlook message
  content during an incident.
- Whether rollback validation should use VM snapshots, uninstall/reinstall, or
  both.
- Whether old retained installer trees under `%ProgramData%\printRxer\installed`
  should be manually pruned during pilot upgrades when the self-contained
  installer path was used.
- Whether named-runtime-user testing is enough for any pilot machine, or whether
  `-PerUserInteractiveAgent` is mandatory for all pilot machines.

## Assumptions Avoided

- This matrix does not claim broad enterprise rollout readiness.
- This matrix does not require collection of live prescription PDFs or extracted
  text for routine pass/fail evidence.
- This matrix does not introduce a backend, SMTP sender, Microsoft Graph sender,
  or any alternate transport.
- This matrix does not treat reported build/test results as independently
  reviewer-verified.
