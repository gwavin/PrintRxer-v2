# printRxer Architecture Notes

## Purpose

`printRxer` exists to bridge a local prescription print workflow to the user's existing Outlook environment with as little additional infrastructure as possible.

In the intended MN-CMS use case, the system sits between:

- a prescription being printed from Cerner PowerChart
- the local Outlook profile already available on the workstation
- a maintained pharmacy Healthmail recipient list

The current design deliberately avoids introducing a separate hosted service, remote relay, or custom mail backend. It is an interim workflow improvement for pharmacy email routing, not a full e-prescribing platform.

## Install Postures

`printRxer` has two supported install postures:

1. `AgentOnly`
   - default baseline
   - installs the managed agent, configuration, working root, and scheduled task
   - does not install the printer queue, driver, port, or native Windows port
     monitor
2. `CustomPrintStack`
   - explicit opt-in
   - adds the print queue, driver, port, and native Windows port monitor
   - enables the print-capture workflow described below

## Custom Print-Stack End-To-End Data Flow

The custom print-stack path is:

1. A user prints to the local `printRxer` queue.
2. The native port monitor captures the raw XPS payload under `%ProgramData%\printRxer\work\spool`.
3. When the print job completes, the port monitor moves the job directory into `%ProgramData%\printRxer\work\incoming`.
4. The managed agent moves the job into `processing` and extracts text directly from the XPS package.
5. The agent renders the XPS pages to an image-based PDF locally.
6. The agent loads pharmacy recipients from a local CSV or Excel workbook for picker search.
7. The agent presents a foreground picker where the user searches for and chooses the intended pharmacy from that curated list, then reviews the PDF filename, subject, and message.
8. After that explicit picker selection, the agent creates an Outlook mail item locally, attaches the PDF, and either sends it through Outlook or displays it for final review, depending on the user's picker action.
9. After Outlook handoff, cancellation, timeout, or failure, the agent deletes
   transient XPS, extracted text, and PDF working files and archives a
   metadata-only job record under `%ProgramData%\printRxer\work\archive`.

The default mail templates are intentionally conservative: the subject uses the
extracted facility or hospital name when available, without appending the
medication name or the literal word `Facility`, and the body uses patient,
prescriber, facility, and phone details without repeating the medication name.

## Active Components

### Native capture layer

- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
- [native/PrintRxer.PortMonitor/README.md](native/PrintRxer.PortMonitor/README.md)

This layer exposes a fixed local port, `printrx:`, and writes captured XPS jobs to disk.

### Managed processing and Outlook handoff

- [agent/PrintRxer.Agent.cs](agent/PrintRxer.Agent.cs)
- [agent/Runtime/AppRuntime.cs](agent/Runtime/AppRuntime.cs)
- [agent/README.md](agent/README.md)

This layer:

- watches the incoming folder
- extracts text from XPS
- renders PDFs locally
- provides fast search over local recipient files
- requires a foreground curated-recipient picker before Outlook handoff
- drives Outlook through COM automation
- archives metadata-only terminal job records

### Driver and installation scaffolding

- [native/PrintRxer.Driver](native/PrintRxer.Driver)
- [installer/PrintRxer.Installer.cs](installer/PrintRxer.Installer.cs)
- [tools/](tools)

These parts install the queue, monitor, driver package, agent, and scheduled task on a workstation.

The default `AgentOnly` install does not install the queue, monitor, driver
package, or port. Those components are installed only with explicit
`CustomPrintStack` approval.

## User/Session Model

`printRxer` supports two local runtime models:

- named runtime user on a named workstation
- per-user interactive agent on shared workstations

The shared-workstation model is enabled explicitly during install. It registers
the agent to start in each logged-in user's Windows session, uses that user's
Outlook profile for COM handoff, and requires owner metadata before processing
captured jobs. This preserves the same-session Outlook rule and avoids a
machine service trying to drive arbitrary Outlook instances.

This model still requires site validation before broad pilot use. In particular,
HSE IT should verify logon activation, Outlook profile availability, job owner
metadata, and support evidence on representative shared workstations.

## Active Outbound Boundary

The active code has one meaningful outbound boundary: Outlook.

`printRxer` itself prepares the message locally. It does not implement a custom transport layer. The runtime does not hand a job to Outlook merely because an alias matched; the user must first choose a recipient from the curated picker. From there, the user can either ask Outlook to send immediately or open the item in Outlook for review.

This distinction matters:

- there is no custom `printRxer` backend or relay service in the active architecture
- there may still be network activity through Outlook depending on mailbox configuration
- the active picker flow reduces accidental recipient selection by requiring an explicit curated-list choice before Outlook is opened

## Recipient Data Model

Recipients are loaded from a local file path defined in [config/printrxer.settings.sample.json](config/printrxer.settings.sample.json).

The intended live data source is a maintained pharmacy Healthmail list. The
software supports generic recipient columns because the supplied workbook format
may vary, but the clinical workflow is pharmacy prescription routing.

The active loader supports:

- CSV files
- `.xlsx` workbooks
- `.xlsm` workbooks

If a folder is configured instead of a single file, the loader prefers files whose names begin with `HM Recipients List` and then selects the newest supported file.

## Reliability And Recovery Behavior

The managed agent keeps separate working directories for:

- `incoming`
- `processing`
- `archive\drafts`
- `archive\sent`
- `archive\unmatched`
- `archive\failed`
- `logs`

If a job is left in `processing` after a crash or interruption, the worker moves it back to `incoming` for recovery review instead of silently discarding it.

Terminal archive folders keep `metadata.json` only. They do not retain the
captured XPS, extracted text, or generated PDF after terminal job handling.

All normal jobs use the picker. The system does not preselect the intended recipient from the printed content.

An administrator can configure noninteractive archive mode for diagnostics or offline follow-up, but the active runtime does not silently choose a recipient.

## Deliberately Excluded Capabilities

The current live path does not include:

- a hosted API or synchronization service owned by this project
- direct Microsoft Graph sending from the active runtime
- direct SMTP sending from the active runtime
- remote recipient lookup
- a separate project-operated database
- a third-party PDF rendering library in the active runtime
