# aperture-labs/legacy-forms

**Test Subject Repository #003** — VB6/COM + IIS Classic ASP legacy enrollment
system. Still live in production despite an unmaintained toolchain.

## Seeded vulnerabilities (for demo purposes)

| # | Class | Component | Reachable via HTTP? |
|---|-------|-----------|---------------------|
| 1 | Unchecked input + SQL injection | `modEnrollment.ProcessEnrollmentForm` | **Yes** — `web/enroll.asp` |
| 2 | Hard-coded credentials | `modSecrets.DB_CONN_STRING` | **Artifact** — compiled into DLL (CWE-798) |
| 3 | Path traversal | `modArchive.ReadArchiveFile` | **No** — `frmAdmin` fat-client only (CWE-22) |

Finding #1 bundles CWE-20 (unbounded notes append) and CWE-89 (dynamic SQL)
in the same subroutine — same untrusted `userName` / `notes` fields.

- **Evidence**: `docs/CALL_PATH.md`, `scripts/verify_call_path.py`.

Expected fleet-triage outcome: **#1 reachable → PR + human review**; **#2
high-severity secret exposure**; **#3 not reachable over HTTP**.

## Linux-runnable checks

```bash
python3 scripts/verify_call_path.py
```
