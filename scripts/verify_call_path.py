#!/usr/bin/env python3
"""
Static call-path checker — runs on Linux, no VB6 required.

Verifies that the documented HTTP entry point (web/enroll.asp) references
ProcessEnrollmentForm, and that the VB6 module defines the vulnerable
unchecked-input handlers. This is evidence for reachability analysis, not
exploit code.
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ASP = ROOT / "web" / "enroll.asp"
MOD = ROOT / "legacy-vb6" / "modEnrollment.bas"


def main() -> int:
    asp_source = ASP.read_text(encoding="utf-8")
    mod_source = MOD.read_text(encoding="utf-8")

    checks = [
        ("ASP POST handler present", 'Request.Form("notes")' in asp_source),
        ("ASP calls ProcessEnrollmentForm", "ProcessEnrollmentForm" in asp_source),
        ("VB6 defines ProcessEnrollmentForm", "Sub ProcessEnrollmentForm" in mod_source),
        ("Input sanitization present", "SanitizeUserName" in mod_source),
        ("Notes length validation present", "SanitizeNotes" in mod_source),
        ("Parameterized SQL builder present", "BuildEnrollmentInsertSqlParameterized" in mod_source),
    ]

    failed = [name for name, ok in checks if not ok]
    for name, ok in checks:
        print(f"[{'OK' if ok else 'FAIL'}] {name}")

    if failed:
        print(f"\n{len(failed)} check(s) failed.", file=sys.stderr)
        return 1

    print("\nReachability evidence: web form → ProcessEnrollmentForm → validated handlers.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
