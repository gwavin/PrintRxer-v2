# HSE Pilot Readiness Checklist

Use this as a concise programme/IT reviewer checklist before handing a
candidate to a pilot site. It does not replace
[RELEASE-CHECKLIST.md](RELEASE-CHECKLIST.md).

## Minimum Evidence

- [ ] Fixed git commit and release artifact identity recorded.
- [ ] Install mode selected: `AgentOnly` or explicitly approved
  `CustomPrintStack`.
- [ ] Custom print stack decision recorded, including whether `printRxer` may be
  set as the default printer.
- [ ] Signing/deployment owner recorded. Pilot candidates should ideally be
  signed by HSE IT or deployed through an HSE-managed software deployment route.
- [ ] Runtime user model selected: named-runtime-user for narrow testing, or
  `-PerUserInteractiveAgent` for shared workstations.
- [ ] For shared workstations, job-owner matching is enabled and Outlook
  handoff remains per logged-in user session.
- [ ] Recipient-data owner, update route, and correction pathway recorded.
- [ ] Direct-send decision recorded: allowed, review-only, or site-specific.
- [ ] Install preflight evidence retained.
- [ ] Clean install evidence retained.
- [ ] Self-test evidence retained.
- [ ] Recipient validation/governance report retained.
- [ ] Harmless print and Outlook review evidence retained when
  `CustomPrintStack` is in scope.
- [ ] Uninstall and reinstall evidence retained.
- [ ] Support owner and escalation path recorded.
- [ ] Rollback owner and rollback method recorded.
- [ ] Residual risks reviewed: wrong-recipient selection, Outlook/environment
  dependency, local metadata/log sensitivity, unsigned/audit-only driver package
  exclusion, and the need for representative two-user shared-workstation
  validation evidence before broad rollout.

## Preferred Handoff Model

HSE IT owns packaging, signing, deployment controls, endpoint validation, and
operational rollout. The MN-CMS/informatics team remains closely involved as
clinical workflow, configuration, recipient-governance, and pilot-validation
subject-matter advisors.

## User Model

Named-runtime-user controlled-test model:

```text
Named workstation
Named runtime user
That runtime user's Outlook profile
One scheduled task principal
One named user session for that controlled test
```

Preferred HSE shared-workstation model:

```text
Machine-wide app install
Per-user interactive agent
Per-user Outlook handoff
Owner-filtered jobs
```

The current per-user interactive agent is intended to support this preferred
model, but pilot handoff should still retain evidence from at least two named
Windows users on a representative shared workstation: each user's picker and
Outlook handoff must appear in that user's own session, and neither user's
agent should process the other's job.

Do not solve the future multi-user requirement by adding SMTP, Microsoft Graph,
HTTP relay, remote recipient lookup, or cross-user Outlook automation.
