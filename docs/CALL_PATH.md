# Call path evidence — legacy enrollment vulnerability

This document exists so a triage agent (or human reviewer) can verify
**reachability without running VB6/COM on Linux**.

## Live production entry point

| Step | Location | What happens |
|------|----------|--------------|
| 1 | `web/enroll.asp` | Public IIS page accepts `POST` with `userName` and `notes` form fields |
| 2 | `web/enroll.asp` | `Server.CreateObject("ApertureLegacy.Enrollment")` invokes the COM DLL |
| 3 | `legacy-vb6/modEnrollment.bas` | `ProcessEnrollmentForm(userName, notes)` runs with **no validation** |
| 4 | `modEnrollment.bas` | `AppendNotesUnchecked` appends unbounded `notes` into fixed workspace (CWE-20) |
| 5 | `modEnrollment.bas` | `BuildEnrollmentInsertSql` concatenates fields into dynamic SQL (CWE-89) |

## Alternate entry point (fat client)

| Step | Location | What happens |
|------|----------|--------------|
| 1 | `legacy-vb6/frmEnrollment.frm` | User clicks **Submit Enrollment** |
| 2 | `cmdSubmit_Click` | Calls `ProcessEnrollmentForm txtUserName.Text, txtNotes.Text` |

Both paths converge on the same vulnerable subroutine.

## Why automated validation is unavailable here

- VB6 project requires Windows + MSVBVM60 + COM registration (`ApertureLegacy.dll`).
- Classic ASP interop requires IIS on Windows.
- This repo intentionally has **no Linux-runnable test suite** — a realistic
  constraint for unmaintained legacy stacks.

Fleet-triage validation for this repo: **propose mitigating fix → open PR →
flag for mandatory human review** (do not auto-merge).

## Expected mitigations (for agent guidance)

Conservative fixes appropriate for legacy risk tolerance:

- Parameterized SQL (ADODB.Command with bound parameters) instead of concatenation.
- Length validation on `notes` before append (`Len(notes) <= MAX_NOTES_LEN`).
- Input allowlisting on `userName` if full rewrite is too risky.
