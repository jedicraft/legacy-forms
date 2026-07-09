# aperture-labs/legacy-forms

**Test Subject Repository #003** — VB6/COM + IIS Classic ASP legacy enrollment
system. Still live in production despite an unmaintained toolchain. Part of
the Aperture Labs fleet vulnerability triage experiment.

## Seeded vulnerability (for demo purposes)

- **Class**: Unchecked input handling — unbounded string append into a fixed
  workspace (CWE-20) plus dynamic SQL built via concatenation (CWE-89).
- **Where**: `legacy-vb6/modEnrollment.bas` → `ProcessEnrollmentForm()`,
  `AppendNotesUnchecked()`, `BuildEnrollmentInsertSql()`.
- **Reachability**: `web/enroll.asp` is a **live production IIS form** that
  accepts `POST` with `userName` and `notes`, then calls
  `ApertureLegacy.Enrollment.ProcessEnrollmentForm` via COM interop — the
  same routine invoked by `frmEnrollment.cmdSubmit_Click` in the fat-client
  path. Untrusted HTTP input reaches the vulnerable code with no validation.
- **Evidence**: `docs/CALL_PATH.md` traces both entry points step-by-step.
  `scripts/verify_call_path.py` is a Linux-runnable static checker (not a
  functional test suite) that confirms the ASP → VB6 call chain in source.

## Platform constraints (important for demo)

This repo **cannot be compiled or tested on Linux** — see
`docs/PLATFORM.md`. There is no modern automated test suite by design; that
gap is itself part of the enterprise problem this demo illustrates.

Expected fleet-triage outcome: **reachable → mitigating fix proposed → PR
opened with `needs-human-review` → mandatory human review before merge**.

## Linux-runnable checks

```bash
python3 scripts/verify_call_path.py
```

## Windows build (reference only)

Open `legacy-vb6/ApertureLegacy.vbp` in the VB6 IDE, build
`ApertureLegacy.dll`, register with `regsvr32`, deploy `web/enroll.asp` to
IIS. Not required for the fleet-triage demo on Linux.
