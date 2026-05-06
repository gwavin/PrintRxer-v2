# Reviewer Guide

## Purpose

This guide is for a technical reviewer who wants to answer a narrow question:

> Does the active `printRxer` code path contain any hidden server, relay, or direct network send path beyond Outlook itself?

The quickest answer is:

- the active path is local until the Outlook handoff
- the active C# runtime uses Outlook COM rather than direct HTTP, Graph, or SMTP calls

## Review Scope

Start with the active files:

- [README.md](../README.md)
- [SECURITY.md](../SECURITY.md)
- [DESIGN.md](../DESIGN.md)
- [agent/PrintRxer.Agent.cs](../agent/PrintRxer.Agent.cs)
- [agent/Runtime/AppRuntime.cs](../agent/Runtime/AppRuntime.cs)
- [agent/README.md](../agent/README.md)
- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](../native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c)
- [tools/Install-PrintRxer.ps1](../tools/Install-PrintRxer.ps1)
- [installer/PrintRxer.Installer.cs](../installer/PrintRxer.Installer.cs)

## Claims And Evidence

### Claim 1: The active runtime captures jobs locally

Evidence:

- `PrintRxerPortMonitor.c` writes captured XPS jobs to `%ProgramData%\printRxer\work\spool` and then moves them into `%ProgramData%\printRxer\work\incoming`
- `WorkingPaths` in `agent/Configuration/AppConfig.cs` defines local `incoming`, `processing`, `archive`, and `logs` directories
- `AppRuntime.Watch` in `agent/Runtime/AppRuntime.cs` watches the local `incoming` directory for faster pickup while retaining the configured polling interval as a fallback

### Claim 2: Recipient loading is local-file based

Evidence:

- `RecipientRecord.Load` in `agent/Recipients/RecipientRecord.cs` loads CSV, `.xlsx`, or `.xlsm` files from the configured local path
- `RecipientPicker.Show` in `agent/Recipients/RecipientPicker.cs` presents only records loaded from that local recipient source; there is no free-form recipient email box
- there is no active remote directory lookup in the managed runtime

### Claim 3: The active runtime does not send mail through raw SMTP or Microsoft Graph

Evidence:

- `OutlookMailer.Compose` in `agent/Outlook/OutlookMailer.cs` creates `Outlook.Application` through COM and uses Outlook mail item methods
- no active HTTP, Graph, or SMTP client appears in the managed agent, installer, native monitor, or install scripts

### Claim 4: There is no project-operated backend in the active path

Evidence:

- the install and runtime scripts operate on local files, local printer components, and local Outlook
- there is no active service URL, API endpoint, or synchronization daemon in the current Windows path

## Audit Commands

Run these from the repository root.

### 1. Search the active path for obvious network transports

```powershell
rg -n "graph.microsoft|HttpClient|HttpWebRequest|Invoke-WebRequest|SmtpClient|Socket|TcpClient|UdpClient|Dns|requests|smtplib|msal" agent native tools installer docs README.md SECURITY.md DEPLOYMENT.md UNINSTALL.md
```

Expected result:

- no active HTTP or SMTP send implementation
- any remaining hits should be documentation text, not active send code

### 2. Locate the actual Outlook handoff

```powershell
rg -n "Outlook.Application|CreateItem|SendUsingAccount|ResolveAll|Display\(|Save\(" agent
```

Expected result:

- hits inside `OutlookMailer`, which is the active message handoff point

### 3. Explain the remaining URI-like strings

```powershell
rg -n "schemas.microsoft.com|printschema" agent native
```

Expected result:

- XPS or print schema identifiers only
- these are format/schema strings, not evidence of runtime network calls

## Important Nuance

A reviewer should distinguish between:

- `printRxer` moving data to a custom server, which the active path does not do
- Outlook syncing or sending mail once `printRxer` has created the Outlook item, which may still occur according to the existing mailbox configuration

The current active workflow uses Outlook only after a user chooses a recipient from the curated picker. Matching can move likely candidates to the top of the picker, but it is not a send or handoff decision. The user then chooses either `Send now` or `Review in Outlook`; both routes remain Outlook COM handoffs, not custom transport.

## Files Worth Reading Closely

### Managed agent

- `ProcessSingleJob` in [agent/Runtime/AppRuntime.cs](../agent/Runtime/AppRuntime.cs): local file processing, matching, and archive flow
- `RecipientRecord.Load` in [agent/Recipients/RecipientRecord.cs](../agent/Recipients/RecipientRecord.cs): local recipient-file loading
- `XpsTextExtractor` in [agent/Rendering/XpsProcessing.cs](../agent/Rendering/XpsProcessing.cs): local text extraction from XPS
- `XpsPdfRenderer` in [agent/Rendering/XpsProcessing.cs](../agent/Rendering/XpsProcessing.cs): local PDF rendering path
- `OutlookMailer` in [agent/Outlook/OutlookMailer.cs](../agent/Outlook/OutlookMailer.cs): Outlook COM handoff

### Native capture layer

- [native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c](../native/PrintRxer.PortMonitor/PrintRxerPortMonitor.c): local capture port monitor

### Installation path

- [tools/Install-PrintRxer.ps1](../tools/Install-PrintRxer.ps1): top-level installer orchestration
- [installer/PrintRxer.Installer.cs](../installer/PrintRxer.Installer.cs): embedded bundle extraction and elevation logic

## What Might Otherwise Confuse A Reviewer

1. The active agent contains strings such as `http://schemas.microsoft.com/...` for XPS relationships.
2. The driver scaffold contains a `https://printrxer.local/printschema/private` namespace string.

These are not active outbound API endpoints.

## Current Bottom Line

A reasonable technical summary of the active branch is:

- `printRxer` is a workstation-side bridge from a local print queue to local Outlook automation
- the active code path is designed to avoid introducing a separate project-controlled transport service
- the main remaining trust assumptions are the Windows workstation, the Outlook profile, and the surrounding organizational mail environment
