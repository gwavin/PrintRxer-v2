# Agent Layout

The managed agent now builds from multiple source files under `agent/` instead of a single monolith.

## Entry points

- `PrintRxer.Agent.cs`: CLI entry point, self-test, and recipient-validation commands
- `Runtime/AppRuntime.cs`: runtime bootstrap, event-driven watch loop with polling fallback, and sample-job creation
- `Runtime/AppRuntime.JobProcessing.cs`: text extraction, background XPS-to-PDF processing, mail token composition, picker-required review, and Outlook handoff preparation after selection
- `Runtime/AppRuntime.State.cs`: archive moves, queue cleanup, runtime security, disk checks, and recipient reload
- `Runtime/AppRuntime.Diagnostics.cs`: stale-job recovery, logging, error summarisation, and report helpers

## Support modules

- `Common/Utilities.cs`: shared helpers, JSON/XML helpers, path security checks, and spooler P/Invoke
- `Common/DiagnosticsModels.cs`: self-test and recipient-validation result models
- `Configuration/AppConfig.cs`: config models and working-path construction
- `Recipients/RecipientRecord.cs`: recipient-file loading and validation
- `Recipients/RecipientTextExtraction.cs`: extracted sender/prescription details and recipient search-text normalization
- `Recipients/RecipientPicker.cs`: WPF foreground picker for curated recipient selection, attachment readiness, attachment naming, subject, and body review
- `Rendering/XpsProcessing.cs`: XPS text extraction and PDF rendering
- `Rendering/SampleJobWriter.cs`: sample XPS generation used by local smoke checks
- `Outlook/OutlookMailer.cs`: Outlook COM composition and handoff

## Validation helpers

- `tools/Build-PrintRxerAgent.ps1`: builds all `agent/**/*.cs` sources and accepts an optional `-OutputPath`
- `tools/Test-PrintRxerAgent.ps1`: repo-local smoke test for unmatched-job archiving and recipient validation
- `tools/Test-PrintRxerMailTemplates.ps1`: regression check proving recognisable recipient text still requires picker selection before Outlook handoff
