# Uninstall Guide

## Scope

This guide covers removal of the current Windows `printRxer` install path.

That includes:

- the scheduled agent task
- the managed agent process
- the `printRxer` printer queue
- the `PrintRxer XPS Driver`
- the `PrintRxer Port Monitor`
- the local working data under `%ProgramData%\printRxer`

## Important caution

Uninstall is a machine-wide administrative action.

Before removing anything:

1. Make sure no important jobs are still waiting in the `printRxer` queue.
2. Review `%ProgramData%\printRxer\work\incoming`, `processing`, and `archive` for anything that should be retained.
3. Prefer taking a VM snapshot or backup first if this is a test machine.

## Recommended script

The repo now includes a single administrative rollback script:

- [tools/Uninstall-PrintRxer.ps1](tools/Uninstall-PrintRxer.ps1)

There is also a smaller helper for the scheduled task only:

- [tools/Uninstall-PrintRxerAgent.ps1](tools/Uninstall-PrintRxerAgent.ps1)

## Recommended uninstall command

Run this from an elevated PowerShell window:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1
```

Self-contained installer equivalent:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall
```

That removes:

1. the scheduled task
2. the running agent process
3. the printer queue
4. the printer port
5. the driver registration
6. the port monitor registration and DLL

By default it leaves `%ProgramData%\printRxer` in place so that logs, archives,
and recipients are not destroyed accidentally.

## Plan-only uninstall

Before changing a machine, generate a rollback plan:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 -PlanOnly
```

Self-contained installer equivalent:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall --plan-only
```

The plan writes a JSON report under `bin\logs` using statuses such as
`NotPresent`, `WouldRemove`, `Preserved`, `Warning`, and `Failed`. It does not
stop processes, remove printer components, unregister the scheduled task, or
delete data.

## Optional data removal

If you also want to remove local working data:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 -RemoveData
```

Self-contained installer equivalent:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall --remove-data
```

Recipient data is preserved by default, even when `-RemoveData` is used. If you
want to remove most data but keep logs:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 -RemoveData -KeepLogs
```

Remove recipient data only when that has been explicitly approved:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Uninstall-PrintRxer.ps1 -RemoveData -RemoveRecipients
```

Self-contained installer equivalents:

```powershell
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall --remove-data --keep-logs
.\MN-CMS-Healthmail-Prescription-Installer-<yyyyMMdd-HHmmss>.exe --uninstall --remove-data --remove-recipients
```

## Minimal rollback

If you do not want a full uninstall, the least disruptive rollback is:

1. stop the running agent
2. unregister the scheduled task
3. leave the queue/driver/monitor installed
4. keep `%ProgramData%\printRxer` intact

That disables the background watcher without fully removing the machine-wide printer components.

## Post-uninstall checks

After removal, run:

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\Test-PrintRxerUninstallState.ps1
```

Then confirm:

1. `Get-Printer -Name 'printRxer'` returns nothing
2. `Get-PrinterDriver -Name 'PrintRxer XPS Driver'` returns nothing
3. the `PrintRxer Agent` scheduled task no longer exists
4. `%ProgramData%\printRxer` has been removed if that was intended

## Support output

The uninstall script writes a transcript to:

- `bin\logs\Uninstall-PrintRxer.log`

It also writes a structured JSON report beside the transcript unless
`-ReportPath` is supplied.
