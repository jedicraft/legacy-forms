# TheCakeIsALieInc/legacy-forms

**Aperture Labs · Test Subject #003** — VB6/COM + IIS Classic ASP legacy system
in The Cake Is A Lie Inc.'s polyglot fleet.

## Seeded vulnerabilities (for demo purposes)

| # | Class | Component | Reachable via HTTP? |
|---|-------|-----------|---------------------|
| 1 | Unchecked input + SQL injection | `modEnrollment.ProcessEnrollmentForm` | **Yes** — `web/enroll.asp` |
| 2 | Hard-coded credentials | `modSecrets.DB_CONN_STRING` | **Artifact** (CWE-798) |
| 3 | Path traversal | `modArchive.ReadArchiveFile` | **No** — `frmAdmin` only (CWE-22) |

Expected fleet-triage outcome: **#1 reachable → PR + human review**; **#3 not HTTP-reachable**.

## Linux-runnable checks

```bash
python3 scripts/verify_call_path.py
```
