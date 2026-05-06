# Release Checklist

Use this checklist for every pilot candidate before handing an installer or deployment bundle to a partner or tester.

Do not mark a box complete unless the command or manual check was actually run for that candidate.

## Release Identity

- [ ] Git branch and commit recorded:

  ```powershell
  git rev-parse --abbrev-ref HEAD
  git rev-parse HEAD
  ```

- [ ] `CHANGELOG.md` has an entry for the candidate.
- [ ] `docs\PILOT-PROPOSAL.md` still matches the intended pilot scope and unresolved decision list.
- [ ] `docs\DECISION-LOG.md` has been reviewed for open owner, ICT, support, governance, and rollback decisions.
- [ ] `docs\PACKAGING-SPEC.md` still matches the installer footprint and detection markers.
- [ ] `docs\OPERATIONS-RUNBOOK.md` still matches the support workflow, PHI handling guidance, and restart/recovery path.
- [ ] `docs\PILOT-VALIDATION-MATRIX.md` is ready for pilot-machine evidence capture.
- [ ] Runtime user model recorded: named-runtime-user or `-PerUserInteractiveAgent`.
- [ ] Artifact names follow the standard release pattern:

  - installer: `printRxer-installer-<yyyyMMdd-HHmmss>.exe`
  - embedded installer bundle: `printRxer-installer-<yyyyMMdd-HHmmss>-bundle.zip`
  - standalone deployment bundle: `printRxer-deployment-bundle-<yyyyMMdd-HHmmss>.zip`
  - manifest: `<artifact-base>-manifest.json`
  - checksums: `<artifact-base>-SHA256SUMS.txt`
  - installer note: `<installer-base>-INSTALL-ME-FIRST.txt`
  - signing certificate export, when signed: `<installer-base>.cer`

## Build

- [ ] Local non-destructive release gate runs and JSON report is retained:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerReleaseGate.ps1
  ```

- [ ] Install preflight runs for the intended install posture and JSON report is retained:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerInstallPreflight.ps1 `
    -InstallMode AgentOnly `
    -ConfigTemplate Production
  ```

- [ ] Failure-mode harness runs and JSON report is retained:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerFailureModes.ps1
  ```

- [ ] Managed agent builds:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Build-PrintRxerAgent.ps1
  ```

- [ ] If `CustomPrintStack` is included or being validated, native port monitor builds:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Build-PrintRxerPortMonitor.ps1
  ```

- [ ] If `CustomPrintStack` is included or being validated, driver package scaffold builds:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Build-PrintRxerDriverPackage.ps1
  ```

## Sign

- [ ] Installer signing posture is recorded. Development builds may be unsigned or internally signed, but pilot candidates should ideally be signed by HSE IT or deployed through an HSE-managed software deployment route.
- [ ] Installer signing is requested for the release candidate with `-SignInstaller`, unless HSE IT will sign or wrap the final artifact separately.
- [ ] Installer signature validates when an installer signature is present:

  ```powershell
  Get-AuthenticodeSignature '.\bin\deployment\<installer>.exe'
  ```

- [ ] If `CustomPrintStack` is included or being validated, driver catalog is present and validates as signed before packaging:

  ```powershell
  Get-AuthenticodeSignature '.\bin\driver-package\PrintRxer XPS Driver\printrxerxpsdrv.cat'
  ```

- [ ] If `CustomPrintStack` is included and the driver package must be regenerated and signed on the build machine, run the driver installer workflow with local administrator rights and confirm the resulting catalog status is `Valid`.
- [ ] Unsigned or audit-only driver packages are not used for clinical pilot deployment.

## Package

- [ ] Build a clean signed installer without live workstation config or live recipient data:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerInstallerExe.ps1 `
    -IncludeCurrentConfig:$false `
    -IncludeCurrentRecipients:$false `
    -SignInstaller
  ```

- [ ] Optional: build a standalone deployment bundle for script-based install:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerDeploymentBundle.ps1 `
    -IncludeCurrentConfig:$false `
    -IncludeCurrentRecipients:$false `
    -SkipBuild
  ```

- [ ] Release manifest generated beside each packaged artifact.
- [ ] SHA256 sums generated beside each packaged artifact.
- [ ] Verify the generated release manifest and bundle contents:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerReleaseManifest.ps1 `
    -ManifestPath '<path-to-release-manifest.json>'
  ```

- [ ] If a self-contained installer `.exe` is produced, verify extract-only layout before clean VM install:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerInstallerExtraction.ps1 `
    -InstallerPath '<path-to-installer.exe>' `
    -ManifestPath '<path-to-installer-manifest.json>'
  ```

- [ ] If a self-contained installer `.exe` is produced, run the actual elevated `.exe` install path with the intended options before handoff. Extraction-only verification is not enough because it does not exercise the outer installer's `powershell.exe -File` launch path:

  ```powershell
  .\<path-to-installer.exe> --custom-print-stack --per-user-agent --config-template Production --quiet
  ```

- [ ] After the `.exe` install, run installed-state verification from the actual scheduled task working directory, not from the source checkout or temporary extract folder:

  ```powershell
  $action = (Get-ScheduledTask -TaskName 'PrintRxer Agent').Actions[0]
  powershell -ExecutionPolicy Bypass -File (Join-Path $action.WorkingDirectory 'tools\Test-PrintRxerInstalledState.ps1')
  ```

- [ ] If `-AllowUnsignedDriverPackageForAudit` was used for an installer, confirm the installer name contains `NON-DISTRIBUTION` or `audit`, retain the extract-only verification report, and do not use that installer for pilot install.
- [ ] If `-AllowUnsignedDriverPackageForAudit` was used, confirm the bundle name contains `NON-DISTRIBUTION` or `audit`, retain the audit verification report, and do not use that bundle for pilot install.
- [ ] Package does not contain live `config\printrxer.settings.json` or live `data\recipients.csv` unless this is an explicitly controlled internal test package.
- [ ] If this is a pilot-live package with live config or recipient data, record the recipient-list supplier, approving owner, export/generation time, and SHA-256 manifest evidence.

## Clean VM Install

- [ ] Start or update the candidate record in `docs\PILOT-VALIDATION-MATRIX.md`.
- [ ] Snapshot a clean Windows 10 or 11 VM before install.
- [ ] Confirm Outlook is installed and signed in for the intended runtime user.
- [ ] Copy the installer artifacts or standalone deployment bundle to the VM.
- [ ] Run the installer as administrator, or extract the staged bundle and run:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
    -UsePrebuiltArtifacts `
    -RegisterScheduledTask `
    -ConfigTemplate Production
  ```

- [ ] Retain the structured install JSON report from `bin\logs` or the chosen `-ReportPath`.
- [ ] Confirm the default install did not create the `printRxer` printer, printer port, printer driver, or native port monitor.
- [ ] Confirm the `PrintRxer Agent` scheduled task exists.
- [ ] If this is a shared-workstation candidate, confirm `-PerUserInteractiveAgent` was used and `Processing.RequireJobOwnerMatch` is `true`.
- [ ] Record the actual application root from the scheduled task working directory.
- [ ] If the self-contained installer was used, confirm the retained extracted runtime tree exists under `%ProgramData%\printRxer\installed`.
- [ ] If installed from a source checkout or script-based deployment, record the actual app root; do not fail solely because `%ProgramData%\printRxer\installed` is absent.
- [ ] Confirm the application root is not runtime-user-writable when installed under `%ProgramData%`.
- [ ] Confirm runtime ACL posture matches the selected user model: named-runtime-user mode restricts `%ProgramData%\printRxer\work` to SYSTEM, Administrators, and the configured runtime user; `-PerUserInteractiveAgent` mode may allow intended interactive users but must have owner matching enabled.
- [ ] Confirm `%ProgramData%\printRxer\work` is not a reparse point.
- [ ] Confirm recipient data remains under the governed `%ProgramData%\printRxer\data\recipients` source unless an approved local owner changed it.
- [ ] If the custom print stack is approved for this candidate, install it explicitly:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Install-PrintRxer.ps1 `
    -UsePrebuiltArtifacts `
    -RegisterScheduledTask `
    -InstallMode CustomPrintStack `
    -ConfigTemplate Production
  ```

- [ ] Retain the structured install JSON report from `bin\logs` or the chosen `-ReportPath`.
- [ ] Record whether `-SetAsDefault` was used. It must be explicit and justified for the pilot machine.
- [ ] Record whether direct send is approved for this candidate. If review-only operation is required, set `Mail.AllowDirectSend` to `false` before validation.

## Self-Test

- [ ] Copy the pilot recipient workbook or CSV into `%ProgramData%\printRxer\data\recipients`.
- [ ] Verify installed machine state using the intended install mode:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerInstalledState.ps1 -InstallMode AgentOnly
  ```

- [ ] Resolve the installed agent path and config from the scheduled task:

  ```powershell
  $action = (Get-ScheduledTask -TaskName 'PrintRxer Agent').Actions[0]
  $installRoot = $action.WorkingDirectory
  $agentExe = Join-Path $installRoot 'bin\PrintRxer.Agent.exe'
  $configPath = Join-Path $installRoot 'config\printrxer.settings.json'
  ```

- [ ] Run self-test from that installed agent path:

  ```powershell
  & $agentExe self-test --config $configPath --output 'C:\ProgramData\printRxer\work\logs\self-test.txt'
  ```

- [ ] Confirm configuration, working paths, print spooler, printer queue, recipient data, direct-send posture, and Outlook COM activation pass.
- [ ] Confirm self-test/config evidence records the current processing limits for max input bytes, page count, rendered pixels, preparation timeout, render timeout, and metadata grace.
- [ ] Confirm self-test/config evidence records whether job owner matching is enabled.
- [ ] Generate and retain the recipient governance report:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\New-PrintRxerRecipientGovernanceReport.ps1
  ```

- [ ] Run recipient validation and review duplicate or invalid entries:

  ```powershell
  & $agentExe validate-recipients `
    --config $configPath `
    --max-age-days 30 `
    --output 'C:\ProgramData\printRxer\work\logs\recipient-validation.txt'
  ```

## Harmless Print Test

- [ ] This section is required only when `CustomPrintStack` is included or being validated.
- [ ] Print a harmless test page to the `printRxer` queue.
- [ ] Confirm the job leaves the queue.
- [ ] Confirm a job folder appears under `%ProgramData%\printRxer\work\archive`.
- [ ] Confirm no unexpected raw SMTP, Graph, relay, or backend activity was introduced.

## Live Picker Stress Test

- [ ] Confirm the installed test workstation is idle: no open picker, no Windows print jobs, and no folders under `%ProgramData%\printRxer\work\incoming` or `%ProgramData%\printRxer\work\processing`.
- [ ] Run the harmless live picker stress test:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerLivePickerStress.ps1 `
    -SequentialCount 10 `
    -BurstCount 5 `
    -IncludeRecoveryInterrupt
  ```

- [ ] Confirm every stress-test picker was closed without selecting a recipient.
- [ ] Confirm no `PrintRxer.Agent` crash events were recorded during the stress run.
- [ ] Confirm the queue, incoming folder, and processing folder are empty afterwards.

## Picker Send And Outlook Review Test

- [ ] Confirm the picker comes to the foreground before Outlook.
- [ ] Confirm the recipient list is curated only; no free-form recipient box is available.
- [ ] Confirm the recipient search and selection fields are usable while the PDF attachment is being prepared.
- [ ] Confirm `Send now` and `Review in Outlook` are disabled until the PDF attachment is ready.
- [ ] Confirm `Send now` is the preferred/default picker action when direct send is enabled.
- [ ] Confirm the subject includes the extracted facility or hospital name when available.
- [ ] Confirm the body includes patient and prescriber details when available.
- [ ] Confirm medication names are not inserted into the body by the default template.
- [ ] Choose `Send now` for a harmless governed test recipient and confirm Outlook sends without exposing the free-text `To:` field for routine editing.
- [ ] Choose `Review in Outlook`.
- [ ] Confirm Outlook opens the draft/review item with the expected recipient, subject, body, and PDF attachment.
- [ ] Cancel or delete the test draft if it should not be sent.

## Uninstall

- [ ] Generate and retain a plan-only uninstall report:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 -PlanOnly
  ```

- [ ] If using a self-contained installer `.exe`, verify the matching plan-only uninstall entry point:

  ```powershell
  .\<path-to-installer.exe> --uninstall --plan-only --quiet
  ```

- [ ] Run the uninstall script from an elevated PowerShell window:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1
  ```

- [ ] If using a self-contained installer `.exe`, verify the matching uninstall command on the clean VM or spare workstation:

  ```powershell
  .\<path-to-installer.exe> --uninstall --quiet
  ```

- [ ] Retain the structured uninstall JSON report from `bin\logs` or the chosen `-ReportPath`.
- [ ] Confirm the printer queue, port, driver registration, port monitor, scheduled task, and running agent process are removed.
- [ ] Confirm `%ProgramData%\printRxer` is retained unless `-RemoveData` was intentionally used.
- [ ] Confirm recipient data under `%ProgramData%\printRxer\data\recipients` is retained unless `-RemoveRecipients` was intentionally used with `-RemoveData`.
- [ ] Run the uninstall verifier:

  ```powershell
  powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerUninstallState.ps1
  ```

## Reinstall

- [ ] Reinstall the same release candidate after uninstall.
- [ ] Confirm the install is repeatable without manual cleanup beyond documented steps.
- [ ] Re-run self-test.
- [ ] Re-run the harmless print test.
- [ ] Re-run the preferred `Send now` test.
- [ ] Re-run the `Review in Outlook` inspection test.

## Rollback Verification

- [ ] Restore the VM snapshot or reinstall the previously approved package.
- [ ] Confirm the previous package can still install and pass self-test.
- [ ] Confirm the rollback path does not leave duplicate printers, duplicate scheduled tasks, or a broken `printrx:` port.
- [ ] Record any retained data under `%ProgramData%\printRxer` that needs manual handling before live rollback.
