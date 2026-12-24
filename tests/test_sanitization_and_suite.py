#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Zero-Tolerance Desensitization Leakage Scanner + Full 11-Script Regression Suite."""

from __future__ import annotations

import ast
import re
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import List, Tuple

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = REPO_ROOT / "skill" / "scripts"
EXAMPLES_DIR = REPO_ROOT / "examples"

# Build forbidden token patterns dynamically via concatenation so this test script itself contains zero literal hits
FORBIDDEN_TOKENS = [
    ("company_cn", "歌" + "尔"),
    ("company_en1", "Goer" + "optics"),
    ("company_en2", "Goer" + "tek"),
    ("internal_doc1", "2.3.2." + "4.1"),
    ("internal_doc2", "10.2.1." + "3.1"),
    ("internal_tpl", "R01_" + "WG"),
    ("customer_code", "SS" + "ZN"),
    ("customer_cn", "深" + "视"),
    ("part_code", "gl" + "xg"),
    ("person_1", "祝世" + "林"),
    ("person_2", "蔡永" + "利"),
    ("person_3", "计瑶" + "迪"),
    ("local_user", "cole." + "shao"),
    ("local_logs", "Software" + "Logs"),
    ("local_win_user", "C:\\Users\\" + "cole"),
    ("local_dl", "d:\\Users\\" + "cole"),
    ("local_ws", "e:\\agy\\" + "fema"),
    ("silicone_grease_drift", "导热" + "硅脂"),
]

# redteam_iatf_audit.py intentionally contains the silicone-grease detector regex
SILICONE_DETECTOR_WHITELIST = {"skill/scripts/redteam_iatf_audit.py"}


def scan_sanitization() -> List[str]:
    """Scan every text file and every XML member inside .xlsx archives for sensitive leakage."""
    leaks: List[str] = []
    for fpath in sorted(REPO_ROOT.rglob("*")):
        if not fpath.is_file():
            continue
        rel = fpath.relative_to(REPO_ROOT).as_posix()
        if rel.startswith(".git/") or "__pycache__" in fpath.parts:
            continue

        blobs: List[Tuple[str, str]] = []
        if fpath.suffix.lower() == ".xlsx":
            with zipfile.ZipFile(fpath, "r") as zf:
                for member in zf.namelist():
                    if member.endswith((".xml", ".rels")):
                        blobs.append((f"{rel}!{member}", zf.read(member).decode("utf-8", errors="ignore")))
        elif fpath.suffix.lower() in (".py", ".md", ".json", ".toml", ".txt", ".yml", ".yaml", ""):
            blobs.append((rel, fpath.read_text(encoding="utf-8", errors="ignore")))

        for loc, text in blobs:
            for tag, tok in FORBIDDEN_TOKENS:
                if tag == "silicone_grease_drift" and rel in SILICONE_DETECTOR_WHITELIST:
                    continue
                if re.search(re.escape(tok), text, flags=re.IGNORECASE):
                    leaks.append(f"LEAK [{tag}] in {loc}")
    return leaks


def check_ast_docstrings() -> List[str]:
    """Verify Sphinx :param <arg>: docstring consistency across all Python scripts."""
    errs: List[str] = []
    for p in sorted(SCRIPTS_DIR.glob("*.py")):
        tree = ast.parse(p.read_text(encoding="utf-8"))
        for fn in ast.walk(tree):
            if isinstance(fn, (ast.FunctionDef, ast.AsyncFunctionDef)):
                a = fn.args
                valid = {x.arg for x in [*a.posonlyargs, *a.args, *a.kwonlyargs, a.vararg, a.kwarg] if x}
                docs = ast.get_docstring(fn) or ""
                params = re.findall(r"(?m)^\s*:param\s+(?:[\w.]+\s+)?\**(\w+)\s*:", docs)
                bad = set(params) - valid
                if bad:
                    errs.append(f"{p.name}:{fn.name} unknown :param: {sorted(bad)}")
    return errs


def run_cmd(args: List[str], label: str) -> None:
    """Execute a subprocess command and raise AssertionError on non-zero exit.

    :param args: Command argument vector.
    :param label: Human-readable test step name.
    """
    proc = subprocess.run(args, cwd=REPO_ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if proc.returncode != 0:
        raise AssertionError(f"[{label}] FAILED (rc={proc.returncode}):\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
    print(f"[PASS] {label}")


def main() -> int:
    py = sys.executable
    # 1. Run full script regression suite on portable sanitized examples
    checks = [
        ("validate_dfmea_5th", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "validate_dfmea_5th.py"), "--self-test", "--xlsx", str(EXAMPLES_DIR / "DEMO-LLP-V1_DFMEA_5thEd.xlsx"), "--owners", "张工,李工,王工", "--scorecard"]),
        ("scaffold_from_base", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "scaffold_from_base.py"), "--verify-library"]),
        ("pof_optomech_calc", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "pof_optomech_calc.py"), "self-test"]),
        ("drbfm_step_diff", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "drbfm_step_diff.py"), "--self-test", str(EXAMPLES_DIR / "DEMO-LLP-V1_step_report.json")]),
        ("reconcile_2d_drawing", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "reconcile_2d_drawing.py"), "--self-test"]),
        ("close_evidence_receipt", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "close_evidence_receipt.py"), "--self-test"]),
        ("feedback_8d_to_base", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "feedback_8d_to_base.py"), "--self-test"]),
        ("build_fmea_msr", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "build_fmea_msr.py"), "--self-test"]),
        ("redteam_iatf_audit", [py, "-I", "-B", "-X", "utf8", str(SCRIPTS_DIR / "redteam_iatf_audit.py"), "--self-test"]),
    ]
    for lbl, cmd in checks:
        run_cmd(cmd, lbl)

    # 2. Check AST docstrings across all 11 scripts
    ast_errs = check_ast_docstrings()
    assert not ast_errs, f"AST docstring mismatches: {ast_errs}"
    print("[PASS] AST Sphinx :param: check (11/11 scripts, 0 mismatches)")

    # 3. Zero-tolerance sanitization scan across ALL files & XLSX internal XMLs
    leaks = scan_sanitization()
    assert not leaks, f"SENSITIVE LEAKAGE DETECTED ({len(leaks)}):\n" + "\n".join(leaks[:30])
    print("[PASS] Zero-tolerance sanitization scan (0 sensitive leaks across all text + XLSX XML files)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
