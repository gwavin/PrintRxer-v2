# AGENTS.md

## Project intent
printRxer is a local Windows print-to-Outlook bridge.
The active runtime path is local-first:
print queue -> native port monitor -> XPS on disk -> managed agent -> local Outlook COM handoff.

## Critical constraints
- Do not introduce a custom backend, relay, SMTP sender, or Microsoft Graph sender in the active runtime.
- Preserve Outlook COM as the active mail handoff unless explicitly instructed otherwise.
- Preserve security hardening and local-first behaviour.
- Prefer conservative refactors over speculative redesign.

## How to work in this repo
- First identify the active runtime path.
- Separate active code from legacy/archive code.
- Prefer splitting oversized files into coherent modules.
- Add or improve tests where feasible.
- Update docs to match code.
- Run validation after each meaningful change batch.

## Validation expectations
- Build the managed agent if toolchain is available.
- Build the native monitor if toolchain is available.
- Run any repo-provided self-test and recipient validation commands.
- Never invent passing results.
- If a toolchain is missing, say so clearly and still perform the strongest remaining checks.

## Documentation expectations
- Keep README, design, deployment, and reviewer-oriented docs aligned with code.
- Document any retained limitations honestly.

## Style
- Use explicit names.
- Prefer simple, modular structure.
- Remove dead or misleading code when safe.
- Keep comments focused on rationale.
