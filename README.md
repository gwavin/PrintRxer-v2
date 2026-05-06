# MN-CMS Healthmail Prescription

MN-CMS Healthmail Prescription, maintained in this repository as `printRxer`,
is a local Windows print-to-Outlook bridge for the MN-CMS prescription workflow
on HSE computers. It is a pragmatic interim routing tool, not a full
e-prescribing platform or a final national solution.

Custom print-stack runtime path:

`print queue -> native port monitor -> XPS on disk -> managed agent -> local Outlook COM handoff`

The default install posture is `AgentOnly`: it installs the managed agent,
configuration, working root, and scheduled task, but does not install the
printer queue, driver, port, or native Windows port monitor. The full print
capture path is enabled only when `CustomPrintStack` is explicitly selected.

## What It Does

- captures prescription print jobs from a dedicated local `printRxer` queue
- converts captured XPS jobs to local image-based PDFs
- loads a local curated Healthmail pharmacy-recipient file for fast search
- shows a foreground picker before Outlook
- requires the user to choose a curated-list recipient
- hands the message to the user's existing Outlook profile for preferred
  `Send now` from the picker, with `Review in Outlook` available for inspection
- keeps transient local payload files only during processing and archives
  metadata-only job records under `%ProgramData%\printRxer`

## What It Does Not Do

- no project-operated backend, relay, or always-on server
- no raw SMTP sender in the active runtime
- no Microsoft Graph sender in the active runtime
- no remote recipient lookup
- no project database
- no claim of formal certification, penetration testing, or production rollout
  approval

Outlook may still sync or send mail according to the configured mailbox. That
network behavior belongs to Outlook and the existing mail environment, not a
custom `printRxer` transport.

## Shared Workstations

For shared clinical workstations, use the per-user interactive-agent install
posture. It keeps the application installed once on the machine, but starts the
agent in each logged-in user's own Windows session so Outlook COM handoff uses
that user's Outlook profile.

Install with:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
  -UsePrebuiltArtifacts `
  -RegisterScheduledTask `
  -PerUserInteractiveAgent `
  -ConfigTemplate Production
```

If the custom print stack is also approved, add `-InstallMode CustomPrintStack`.
Do not add SMTP, Microsoft Graph, HTTP relay, or a machine service that drives
Outlook across sessions.

The older named-runtime-user posture remains available for narrow controlled
testing:

- named workstation
- named runtime user
- that runtime user's Outlook profile
- one scheduled task principal
- one named user session for that controlled test

In per-user mode, print jobs carry submitting-user metadata from the Windows
print subsystem and each agent processes only jobs matching its own Windows
identity. Jobs without ownership metadata fail closed once committed.

## Clinical Workflow Justification

printRxer is intended as a pragmatic interim improvement to the current
email-based prescription workflow. It helps prescribers route prescriptions to
the correct pharmacy address without having to manually search Outlook, previous
emails, or local address lists.

See [Clinical workflow justification](docs/clinical-workflow-justification.md).

## Start By Role

Pilot owner or governance reviewer:

- [docs/clinical-workflow-justification.md](docs/clinical-workflow-justification.md)
- [docs/HSE-PILOT-READINESS-CHECKLIST.md](docs/HSE-PILOT-READINESS-CHECKLIST.md)
- [docs/PILOT-PROPOSAL.md](docs/PILOT-PROPOSAL.md)
- [docs/DECISION-LOG.md](docs/DECISION-LOG.md)
- [docs/PILOT-VALIDATION-MATRIX.md](docs/PILOT-VALIDATION-MATRIX.md)
- [docs/RELEASE-CHECKLIST.md](docs/RELEASE-CHECKLIST.md)

Desktop engineering or installer reviewer:

- [INSTALL-CHECKLIST.md](INSTALL-CHECKLIST.md)
- [DEPLOYMENT.md](DEPLOYMENT.md)
- [docs/CONFIGURATION.md](docs/CONFIGURATION.md)
- [docs/PACKAGING-SPEC.md](docs/PACKAGING-SPEC.md)
- [docs/SECOND-MACHINE-INSTALL.md](docs/SECOND-MACHINE-INSTALL.md)
- [UNINSTALL.md](UNINSTALL.md)

Support analyst:

- [docs/CONFIGURATION.md](docs/CONFIGURATION.md)
- [docs/OPERATIONS-RUNBOOK.md](docs/OPERATIONS-RUNBOOK.md)
- [docs/SUPPORT-LOG-GUIDE.md](docs/SUPPORT-LOG-GUIDE.md)

Security, safety, or code reviewer:

- [SECURITY.md](SECURITY.md)
- [THREAT-MODEL.md](THREAT-MODEL.md)
- [SAFETY-CASE.md](SAFETY-CASE.md)
- [docs/REVIEWER-GUIDE.md](docs/REVIEWER-GUIDE.md)
- [DESIGN.md](DESIGN.md)
- [docs/HSE-SECURITY-CHANGE-SUMMARY.md](docs/HSE-SECURITY-CHANGE-SUMMARY.md)

Release history:

- [CHANGELOG.md](CHANGELOG.md)

## Code Entry Points

- [agent/PrintRxer.Agent.cs](agent/PrintRxer.Agent.cs): managed entry point,
  self-test, and recipient validation
- [agent/Runtime/AppRuntime.cs](agent/Runtime/AppRuntime.cs): job processing
  pipeline
- [agent/README.md](agent/README.md): managed agent module map
- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c):
  native XPS capture monitor
- [installer/PrintRxer.Installer.cs](installer/PrintRxer.Installer.cs):
  self-contained installer bootstrapper
- [tools/Install-PrintRxer.ps1](tools/Install-PrintRxer.ps1): top-level
  install script

## Build And Install Pointer

A plain GitHub checkout is source code. It does not include generated installer
artifacts or staged `bin\` payloads. Target machines should use a packaged
installer or staged deployment bundle built on a build machine.

The default installer posture is agent-only: it installs the managed agent and
scheduled task, but does not install the native port monitor, printer driver,
print queue, or change the workstation default printer. The custom Windows
print stack requires explicit `-InstallMode CustomPrintStack`; making it the
default printer also requires explicit `-SetAsDefault`.

Build a clean signed installer without live workstation config or live recipient
data:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerInstallerExe.ps1 `
  -IncludeCurrentConfig:$false `
  -IncludeCurrentRecipients:$false `
  -SignInstaller
```

Or build a script-based deployment bundle:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerDeploymentBundle.ps1 `
  -IncludeCurrentConfig:$false `
  -IncludeCurrentRecipients:$false `
  -SkipBuild
```

Do not start on a live machine. Use a clean VM or spare workstation and a
harmless test print before any live clinical use. The preferred pilot action is
`Send now` from the curated picker after the recipient is selected; `Review in
Outlook` remains available when inspection is needed.

Run local checks before packaging:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerAgent.ps1
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerMailTemplates.ps1
```

On an installed test workstation with an idle queue, run the live picker stress
test before pilot handoff. It submits harmless print jobs, closes the picker
without selecting a recipient, and fails if `PrintRxer.Agent` crash events are
recorded:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerLivePickerStress.ps1 `
  -SequentialCount 10 `
  -BurstCount 5 `
  -IncludeRecoveryInterrupt
```
