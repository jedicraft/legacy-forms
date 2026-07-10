#!/usr/bin/env python3
"""Static call-path and seed checks — runs on Linux, no VB6 required."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ASP = ROOT / "web" / "enroll.asp"
MOD = ROOT / "legacy-vb6" / "modEnrollment.bas"
SECRETS = ROOT / "legacy-vb6" / "modSecrets.bas"
ARCHIVE = ROOT / "legacy-vb6" / "modArchive.bas"
ADMIN = ROOT / "legacy-vb6" / "frmAdmin.frm"


def main() -> int:
    asp_source = ASP.read_text(encoding="utf-8")
    mod_source = MOD.read_text(encoding="utf-8")
    secrets_source = SECRETS.read_text(encoding="utf-8")
    archive_source = ARCHIVE.read_text(encoding="utf-8")
    admin_source = ADMIN.read_text(encoding="utf-8")

    checks = [
        ("ASP POST handler present", 'Request.Form("notes")' in asp_source),
        ("ASP calls ProcessEnrollmentForm", "ProcessEnrollmentForm" in asp_source),
        ("VB6 defines ProcessEnrollmentForm", "Sub ProcessEnrollmentForm" in mod_source),
        ("Unchecked append present", "AppendNotesUnchecked" in mod_source),
        ("Dynamic SQL concat present", "BuildEnrollmentInsertSql" in mod_source),
        ("Hard-coded DB credentials present", "Password=" in secrets_source),
        ("Path traversal helper present", "ReadArchiveFile" in archive_source),
        ("Archive helper not referenced by enroll.asp", "ReadArchiveFile" not in asp_source),
        ("Archive reachable from admin form only", "ReadArchiveFile" in admin_source),
    ]

    failed = [name for name, ok in checks if not ok]
    for name, ok in checks:
        print(f"[{'OK' if ok else 'FAIL'}] {name}")

    if failed:
        print(f"\n{len(failed)} check(s) failed.", file=sys.stderr)
        return 1

    print(
        "\nReachability evidence: enroll.asp → ProcessEnrollmentForm (reachable); "
        "modSecrets (artifact exposure); modArchive via frmAdmin only (not HTTP)."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
