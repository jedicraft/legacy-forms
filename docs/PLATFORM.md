# Platform constraints

This repository **cannot be compiled or executed on Linux**. That is
intentional — it models legacy VB6/COM + IIS Classic ASP systems that remain
in production long after their build toolchain disappears from modern CI.

## What runs where

| Component | Host | Notes |
|-----------|------|-------|
| `legacy-vb6/*.bas`, `*.frm` | Windows + VB6 IDE | Builds `ApertureLegacy.dll` |
| `web/enroll.asp` | Windows + IIS | Live enrollment form (still in prod) |
| Fleet triage agent | Linux/macOS/Windows | Static reachability analysis only |

## Implications for fleet triage

- Do **not** expect `npm test`, `pytest`, or similar to pass — none exist.
- Reachability must be established via code tracing (see `docs/CALL_PATH.md`).
- Remediation PRs require **human review** before merge; label with
  `needs-human-review`.

## Windows build (reference only)

```
' Open legacy-vb6/ApertureLegacy.vbp in VB6 IDE on a Windows workstation.
' Build → Make ApertureLegacy.dll
' regsvr32 ApertureLegacy.dll
' Deploy enroll.asp to IIS virtual directory /legacy/
```

These steps are documented for completeness; they are **not** part of the
Linux demo workflow.
