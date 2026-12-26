#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CAE/Verification Evidence Hash Closure Receipt Writer for 5th-Ed Opto-Mechanical DFMEA (T2.2).

Enforces hard PDCA closure gates:
1. Refuses in-place overwrite of the source DFMEA .xlsx workbook.
2. Verifies the real disk evidence file exists and is non-empty, computes its SHA-256 digest,
   and embeds the full SHA-256 into Column V (Evidence of Action Taken).
3. Enforces Enterprise Guideline 3.9.1 severity invariance: opt_S (Col X) MUST equal initial S (Col H).
4. Updates Column U ('完成'), Column W (close_date), Columns Y/Z (new_o/new_d), preserves integer
   number_format='0' and native 5th-Ed '=IF(...)' AP formula in Column AA, and rejects closure if
   post-closure AP remains 'H'.
5. Normalizes openpyxl workbook view hygiene (tabSelected=True only on sheet 0, topLeftCell='A1'),
   validates the output copy via validate_dfmea_5th.py (0 Error), and emits a .project/pending_updates.json
   closure audit summary with evidence SHA-256 traceability.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import validate_dfmea_5th as val5  # noqa: E402

DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
ROW_NUM_RE = re.compile(r"^R?(\d+)$", flags=re.IGNORECASE)
SHEET_REF_RE = re.compile(r"'?DFMEA表格'?!\$?[A-Z]+\$?(\d+)")

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
DEFAULT_SELFTEST_XLSX = REPO_ROOT / "examples" / "DEMO-LLP-V1_DFMEA_5thEd.xlsx"
DEFAULT_SELFTEST_EVIDENCE = REPO_ROOT / "examples" / "DEMO-LLP-V1_step_report.json"
import tempfile as _tf
_TMP_T22 = Path(_tf.gettempdir()) / "optomech_fmea_selftest_t22"
DEFAULT_SELFTEST_OUT = _TMP_T22 / "t22_closed_test.xlsx"
DEFAULT_SELFTEST_PENDING = _TMP_T22 / ".project" / "pending_updates.json"


def compute_file_sha256(file_path: Path) -> Tuple[str, int]:
    """Verify a disk file exists and is non-empty, returning its SHA-256 hex digest and byte size.

    :param file_path: Path to the target file on disk.
    """
    if not file_path.is_file():
        raise FileNotFoundError(f"Evidence file does not exist: {file_path}")
    size_bytes = file_path.stat().st_size
    if size_bytes <= 0:
        raise ValueError(f"Evidence file is empty (0 bytes) and cannot close a DFMEA action: {file_path}")
    hasher = hashlib.sha256()
    with file_path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(262144), b""):
            hasher.update(chunk)
    return hasher.hexdigest(), size_bytes


def ap_excel_formula(s_col: str, o_col: str, d_col: str, row_idx: int) -> str:
    """Build native AIAG & VDA 5th-Ed Action Priority (AP) Excel formula compatible with Excel and WPS.

    :param s_col: Column letter for Severity S (1-10).
    :param o_col: Column letter for Occurrence O (1-10).
    :param d_col: Column letter for Detection D (1-10).
    :param row_idx: 1-based worksheet row index.
    """
    return val5.ap_excel_formula(s_col, o_col, d_col, row_idx)


def validate_close_date(close_date: str) -> str:
    """Validate that close_date follows strict ISO YYYY-MM-DD calendar format.

    :param close_date: Closure date string to validate.
    """
    cleaned = close_date.strip()
    if not DATE_RE.fullmatch(cleaned):
        raise ValueError(f"close_date must be YYYY-MM-DD, got {close_date!r}")
    datetime.strptime(cleaned, "%Y-%m-%d")
    return cleaned


def validate_rating(value: int, label: str) -> int:
    """Validate an integer AIAG-VDA rating in the closed range 1..10.

    :param value: Rating value to validate.
    :param label: Diagnostic label such as 'new_o' or 'new_d'.
    """
    return val5.parse_rating_1_10(value, label)


def ensure_distinct_output(src_path: Path, out_path: Path) -> None:
    """Enforce no-in-place-overwrite rule by verifying source and output paths are distinct.

    :param src_path: Input DFMEA .xlsx path.
    :param out_path: Output DFMEA .xlsx path.
    """
    val5.ensure_distinct_paths(out_path, [src_path], label="output workbook")


def locate_target_row(wb: Workbook, ws: Worksheet, row_id: str) -> int:
    """Locate the 1-based Excel row index in 'DFMEA表格' matching a logical row_id.

    Supports bracket tags like '[STR-09]' in Column AB (remark), exact row index 'R17'/'17',
    and cross-sheet lookup via '特殊特性与解析校核' Column A/B formula reference.

    :param wb: Loaded openpyxl Workbook.
    :param ws: The 'DFMEA表格' worksheet.
    :param row_id: Target row identifier such as 'STR-09', 'OPT-02', or 'R17'.
    """
    token = row_id.strip()
    if not token:
        raise ValueError("row_id must be a non-empty string")
    bracket_pat = re.compile(rf"\[{re.escape(token)}\]", flags=re.IGNORECASE)

    # 1. Exact bracket tag match in Column AB (col 28, remark)
    matches: List[int] = []
    for r in range(10, ws.max_row + 1):
        rem = str(ws.cell(r, 28).value or "")
        if bracket_pat.search(rem):
            matches.append(r)
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        raise ValueError(f"Ambiguous row_id {row_id!r} matched multiple rows in DFMEA表格: {matches}")

    # 2. Cross-sheet lookup in '特殊特性与解析校核'
    if "特殊特性与解析校核" in wb.sheetnames:
        ws_sc = wb["特殊特性与解析校核"]
        for r in range(1, ws_sc.max_row + 1):
            a_val = str(ws_sc.cell(r, 1).value or "").strip()
            if a_val.casefold() == token.casefold():
                b_val = str(ws_sc.cell(r, 2).value or "")
                m_ref = SHEET_REF_RE.search(b_val)
                if m_ref:
                    target_r = int(m_ref.group(1))
                    if 10 <= target_r <= ws.max_row:
                        return target_r

    # 3. Direct row number like 'R17' or '17'
    m_num = ROW_NUM_RE.fullmatch(token)
    if m_num:
        target_r = int(m_num.group(1))
        if 10 <= target_r <= ws.max_row and any(
            ws.cell(target_r, c).value not in (None, "") for c in range(1, 15)
        ):
            return target_r

    raise KeyError(f"Could not locate row_id {row_id!r} in DFMEA表格")


def normalize_workbook_views(wb: Workbook) -> None:
    """Normalize openpyxl sheetView attributes to prevent Excel [Group] mode and freeze offset bugs.

    :param wb: Workbook whose worksheet views will be normalized in-place before saving.
    """
    wb.active = 0
    for idx, sheet in enumerate(wb.worksheets):
        if sheet.views and sheet.views.sheetView:
            sv = sheet.views.sheetView[0]
            sv.tabSelected = idx == 0
            sv.topLeftCell = "A1"
            sv.showGridLines = True


def _validate_pending_schema(payload: Any, pending_path: Path) -> Dict[str, Any]:
    """Strictly validate pending_updates.json schema including closed_evidence_receipts type.

    :param payload: Parsed JSON object from pending_updates.json.
    :param pending_path: Path for error diagnostics.
    """
    if not isinstance(payload, dict) or payload.get("schema") != 1 or not isinstance(payload.get("items"), list):
        raise ValueError(f"Existing pending_updates.json has invalid schema: {pending_path}")
    if "closed_evidence_receipts" in payload and not isinstance(payload["closed_evidence_receipts"], list):
        raise ValueError(
            f"Existing pending_updates.json 'closed_evidence_receipts' must be a list: {pending_path}"
        )
    return payload


def update_pending_updates_audit(
    pending_path: Path,
    out_xlsx: Path,
    out_sha256: str,
    receipt_record: Dict[str, Any],
) -> Dict[str, Any]:
    """Write or merge a project-sync compliant closure audit summary into .project/pending_updates.json.

    :param pending_path: Target path for pending_updates.json.
    :param out_xlsx: Newly generated closed DFMEA .xlsx path.
    :param out_sha256: SHA-256 hex digest of out_xlsx.
    :param receipt_record: Structured closure receipt metadata dictionary.
    """
    tz_cn = timezone(timedelta(hours=8))
    now_iso = datetime.now(tz_cn).isoformat(timespec="seconds")

    if pending_path.is_file():
        payload = _validate_pending_schema(json.loads(pending_path.read_text(encoding="utf-8-sig")), pending_path)
    else:
        payload = {"schema": 1, "updated_at": now_iso, "source_ref": "", "items": [], "closed_evidence_receipts": []}

    payload["updated_at"] = now_iso
    payload["source_ref"] = f"{out_xlsx.name}@sha256:{out_sha256}"

    row_id = str(receipt_record["row_id"])
    item_id = f"receipt-{re.sub(r'[^A-Za-z0-9_-]+', '-', row_id).lower()}"
    new_item: Dict[str, Any] = {
        "id": item_id,
        "scope": "G06",
        "target": f"{out_xlsx.name} [{row_id}] {receipt_record['evidence_doc']}",
        "status": "已同步",
        "reason": (
            f"凭真实证据文件闭环（{Path(receipt_record['evidence_file']).name} | "
            f"SHA-256: {receipt_record['evidence_sha256']}），状态=完成，完成日期={receipt_record['close_date']}，"
            f"opt_S={receipt_record['after']['opt_s']}（遵循3.9.1条维持初始S不变），"
            f"opt_O={receipt_record['after']['opt_o']}，opt_D={receipt_record['after']['opt_d']}，"
            f"opt_AP={receipt_record['after']['opt_ap']}。"
        ),
        "owner": str(receipt_record.get("owner_name") or "未指定"),
        "evidence_sha256": receipt_record["evidence_sha256"],
        "closed_date": receipt_record["close_date"],
    }

    items: List[Dict[str, Any]] = payload["items"]
    replaced = False
    for idx, existing in enumerate(items):
        if isinstance(existing, dict) and existing.get("id") == item_id:
            items[idx] = new_item
            replaced = True
            break
    if not replaced:
        items.append(new_item)

    receipts = payload.setdefault("closed_evidence_receipts", [])
    if isinstance(receipts, list):
        receipts = [r for r in receipts if not (isinstance(r, dict) and r.get("row_id") == row_id)]
        receipts.append(receipt_record)
        payload["closed_evidence_receipts"] = receipts

    pending_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_fd, tmp_name = _tf.mkstemp(prefix=".tmp_pending_", suffix=".json", dir=str(pending_path.parent))
    try:
        with os.fdopen(tmp_fd, "w", encoding="utf-8") as fh:
            fh.write(json.dumps(payload, ensure_ascii=False, indent=2) + "\n")
        os.replace(tmp_name, pending_path)
    except Exception:
        if os.path.exists(tmp_name):
            try:
                os.unlink(tmp_name)
            except OSError:
                pass
        raise
    return payload


def close_evidence_receipt(
    dfmea_xlsx: Path,
    row_id: str,
    evidence_file: Path,
    evidence_doc: str,
    close_date: str,
    new_o: int,
    new_d: int,
    out_xlsx: Path,
    pending_json: Optional[Path] = None,
    allowed_owners: Optional[Set[str]] = None,
) -> Dict[str, Any]:
    """Close a DFMEA action row with cryptographic evidence SHA-256 verification and 5th-Ed validation.

    :param dfmea_xlsx: Read-only input DFMEA .xlsx workbook path.
    :param row_id: Target DFMEA row identifier (e.g. 'STR-09' or 'R17').
    :param evidence_file: Path to the real non-empty verification report or ECN file on disk.
    :param evidence_doc: Document title or controlled report ID recorded in Column V.
    :param close_date: Closure date in ISO YYYY-MM-DD format written to Column W.
    :param new_o: Post-closure Occurrence rating (1..10) written to Column Y.
    :param new_d: Post-closure Detection rating (1..10) written to Column Z.
    :param out_xlsx: Output path for the new closed DFMEA .xlsx copy (must differ from dfmea_xlsx).
    :param pending_json: Optional path to .project/pending_updates.json audit summary.
    :param allowed_owners: Optional whitelist of exact personal names for validator checks.
    """
    if not dfmea_xlsx.is_file():
        raise FileNotFoundError(f"Source DFMEA workbook not found: {dfmea_xlsx}")
    ensure_distinct_output(dfmea_xlsx, out_xlsx)

    target_pending = pending_json if pending_json is not None else (out_xlsx.parent / ".project" / "pending_updates.json")
    val5.ensure_distinct_paths(out_xlsx, [dfmea_xlsx, evidence_file, target_pending], label="output workbook")
    val5.ensure_distinct_paths(target_pending, [dfmea_xlsx, evidence_file], label="pending_updates.json")

    ev_doc_clean = evidence_doc.strip()
    if not ev_doc_clean:
        raise ValueError("evidence_doc must be a non-empty document ID or report title")

    ev_sha256, ev_size = compute_file_sha256(evidence_file)
    clean_date = validate_close_date(close_date)
    o_val = validate_rating(new_o, "new_o")
    d_val = validate_rating(new_d, "new_d")

    # Pre-validate existing pending_updates.json schema before any write/publish
    if target_pending.is_file():
        _validate_pending_schema(json.loads(target_pending.read_text(encoding="utf-8-sig")), target_pending)

    wb = openpyxl.load_workbook(dfmea_xlsx, data_only=False)
    if "DFMEA表格" not in wb.sheetnames:
        raise ValueError(f"Workbook missing required sheet 'DFMEA表格': {wb.sheetnames}")
    ws = wb["DFMEA表格"]

    row_idx = locate_target_row(wb, ws, row_id)

    raw_s = ws.cell(row_idx, 8).value
    raw_o = ws.cell(row_idx, 12).value
    raw_d = ws.cell(row_idx, 14).value
    try:
        init_s = val5.parse_rating_1_10(raw_s, "init_s")
        init_o = val5.parse_rating_1_10(raw_o, "init_o")
        init_d = val5.parse_rating_1_10(raw_d, "init_d")
    except Exception as exc:
        raise ValueError(f"Row {row_idx} ({row_id}) has invalid initial S/O/D: ({raw_s!r}, {raw_o!r}, {raw_d!r})") from exc

    init_ap = val5.calc_ap_5th(init_s, init_o, init_d)
    opt_pc = str(ws.cell(row_idx, 17).value or "").strip()
    opt_dc = str(ws.cell(row_idx, 18).value or "").strip()
    if init_ap == "L" and opt_pc in ("", "无") and opt_dc in ("", "无"):
        raise ValueError(f"Row {row_idx} ({row_id}) is a baseline AP=L row without actions (Guideline 3.19)")

    # Guideline 3.9.1 hard gate: opt_S MUST equal initial S (never silently downgrade S)
    opt_s = init_s
    new_ap = val5.calc_ap_5th(opt_s, o_val, d_val)
    if new_ap == "H":
        raise ValueError(
            f"Closure rejected for {row_id} (Row {row_idx}): post-closure AP remains 'H' "
            f"for (opt_S={opt_s}, new_o={o_val}, new_d={d_val})"
        )

    before_snapshot = {
        "status": ws.cell(row_idx, 21).value,
        "evidence": ws.cell(row_idx, 22).value,
        "close_date": ws.cell(row_idx, 23).value,
        "opt_s": ws.cell(row_idx, 24).value,
        "opt_o": ws.cell(row_idx, 25).value,
        "opt_d": ws.cell(row_idx, 26).value,
    }

    evidence_text = (
        f"{ev_doc_clean} [证据文件: {evidence_file.name} | "
        f"SHA-256: {ev_sha256} | 大小: {ev_size} B | 闭环日期: {clean_date}]"
    )

    # Write closure columns while protecting integer formats and rebuilding canonical Col AA formula
    ws.cell(row_idx, 21, value="完成").number_format = "General"
    ws.cell(row_idx, 22, value=evidence_text).number_format = "General"
    ws.cell(row_idx, 23, value=clean_date).number_format = "@"

    for col_idx, int_val in ((24, opt_s), (25, o_val), (26, d_val)):
        cell = ws.cell(row_idx, col_idx, value=int_val)
        cell.number_format = "0"

    # Guarantee initial S/O/D integer formats remain clean
    for col_idx in (8, 12, 14):
        ws.cell(row_idx, col_idx).number_format = "0"

    aa_cell = ws.cell(row_idx, 27)
    aa_cell.value = ap_excel_formula("X", "Y", "Z", row_idx)
    aa_cell.number_format = "General"

    normalize_workbook_views(wb)

    # Save to same-directory temp file, audit it, and publish atomically ONLY after 0 errors
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    tmp_fd, tmp_name = _tf.mkstemp(prefix=".tmp_dfmea_close_", suffix=".xlsx", dir=str(out_xlsx.parent))
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)
    backup_bytes: Optional[bytes] = None
    had_existing_out = out_xlsx.exists()
    try:
        wb.save(tmp_path)
        errs, warns, extracted_rows, has_4_sheets = val5.audit_xlsx(tmp_path, allowed_owners=allowed_owners)
        scorecard = val5.compute_scorecard(extracted_rows, errs, warns, has_4_sheets)
        if errs:
            raise RuntimeError(
                f"Post-closure validate_dfmea_5th audit FAILED with {len(errs)} errors: {errs[:10]}"
            )

        out_sha256, out_size = compute_file_sha256(tmp_path)
        owner_name = str(ws.cell(row_idx, 19).value or "").strip()

        receipt_record: Dict[str, Any] = {
            "row_id": row_id,
            "excel_row": row_idx,
            "owner_name": owner_name,
            "source_workbook": str(dfmea_xlsx),
            "output_workbook": str(out_xlsx),
            "output_workbook_sha256": out_sha256,
            "output_workbook_size_bytes": out_size,
            "evidence_doc": ev_doc_clean,
            "evidence_file": str(evidence_file.resolve()),
            "evidence_sha256": ev_sha256,
            "evidence_size_bytes": ev_size,
            "close_date": clean_date,
            "initial": {"s": init_s, "o": init_o, "d": init_d, "ap": init_ap},
            "before": before_snapshot,
            "after": {
                "status": "完成",
                "opt_s": opt_s,
                "opt_o": o_val,
                "opt_d": d_val,
                "opt_ap": new_ap,
                "severity_invariant_3_9_1": opt_s == init_s,
                "col_aa_formula_preserved": val5.is_valid_ap_formula(aa_cell.value, "X", "Y", "Z", row_idx),
            },
            "validation": {
                "errors": len(errs),
                "warnings": len(warns),
                "scorecard": scorecard,
            },
        }

        if had_existing_out:
            backup_bytes = out_xlsx.read_bytes()
        os.replace(tmp_path, out_xlsx)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise

    try:
        update_pending_updates_audit(target_pending, out_xlsx, out_sha256, receipt_record)
    except Exception as exc:
        if had_existing_out and backup_bytes is not None:
            out_xlsx.write_bytes(backup_bytes)
        elif not had_existing_out and out_xlsx.exists():
            try:
                out_xlsx.unlink()
            except OSError:
                pass
        raise RuntimeError(f"Audit ledger sync failed; rolled back output workbook {out_xlsx}: {exc}") from exc

    receipt_record["pending_updates_json"] = str(target_pending)
    return receipt_record


def run_self_test(
    dfmea_xlsx: Optional[Path] = None,
    evidence_file: Optional[Path] = None,
) -> int:
    """Run end-to-end T2.2 self-test closing STR-09 using real disk evidence and asserting hard gates.

    :param dfmea_xlsx: Optional source DFMEA .xlsx fixture path (defaults to repo example).
    :param evidence_file: Optional real non-empty evidence file path (defaults to repo example).
    """
    src_xlsx = dfmea_xlsx if dfmea_xlsx is not None else DEFAULT_SELFTEST_XLSX
    ev_file = evidence_file if evidence_file is not None else DEFAULT_SELFTEST_EVIDENCE
    out_xlsx = DEFAULT_SELFTEST_OUT
    pending_path = DEFAULT_SELFTEST_PENDING

    src_sha_before, _ = compute_file_sha256(src_xlsx)
    ev_sha_expected, _ = compute_file_sha256(ev_file)

    # Negative Gate 1: In-place overwrite MUST be rejected
    try:
        close_evidence_receipt(
            dfmea_xlsx=src_xlsx,
            row_id="STR-09",
            evidence_file=ev_file,
            evidence_doc="Negative-Test-InPlace",
            close_date="2026-12-24",
            new_o=2,
            new_d=2,
            out_xlsx=src_xlsx,
            pending_json=pending_path,
        )
        raise AssertionError("Gate 1 failed: in-place overwrite was not rejected")
    except ValueError:
        pass

    # Negative Gate 2: Non-existent evidence file MUST be rejected
    try:
        close_evidence_receipt(
            dfmea_xlsx=src_xlsx,
            row_id="STR-09",
            evidence_file=out_xlsx.parent / "non_existent_evidence_report.pdf",
            evidence_doc="Negative-Test-MissingEvidence",
            close_date="2026-12-24",
            new_o=2,
            new_d=2,
            out_xlsx=out_xlsx,
            pending_json=pending_path,
        )
        raise AssertionError("Gate 2 failed: missing evidence file was not rejected")
    except FileNotFoundError:
        pass

    # Negative Gate 3: Closure with remaining AP=H MUST be rejected
    try:
        close_evidence_receipt(
            dfmea_xlsx=src_xlsx,
            row_id="STR-09",
            evidence_file=ev_file,
            evidence_doc="Negative-Test-StillHighAP",
            close_date="2026-12-24",
            new_o=8,
            new_d=5,
            out_xlsx=out_xlsx,
            pending_json=pending_path,
        )
        raise AssertionError("Gate 3 failed: post-closure AP=H was not rejected")
    except ValueError:
        pass

    # Positive Closure Test: Close STR-09 with real disk evidence file
    receipt = close_evidence_receipt(
        dfmea_xlsx=src_xlsx,
        row_id="STR-09",
        evidence_file=ev_file,
        evidence_doc="《LD压环-v1中心孔扩孔至φ4.70mm ECN及DMU零干涉校核闭环报告》",
        close_date="2026-12-24",
        new_o=2,
        new_d=2,
        out_xlsx=out_xlsx,
        pending_json=pending_path,
        allowed_owners={"张工", "李工", "王工"},
    )

    # Re-open saved workbook and assert every single cell, formula, format, and view attribute
    wb_check = openpyxl.load_workbook(out_xlsx, data_only=False)
    tab_flags = [bool(s.views.sheetView[0].tabSelected) for s in wb_check.worksheets]
    assert tab_flags == [True] + [False] * (len(tab_flags) - 1), f"Bad tabSelected: {tab_flags}"
    for s in wb_check.worksheets:
        assert s.views.sheetView[0].topLeftCell == "A1", f"Bad topLeftCell on {s.title}"

    ws_check = wb_check["DFMEA表格"]
    r_idx = receipt["excel_row"]
    assert ws_check.cell(r_idx, 21).value == "完成", "Col U must be '完成'"
    assert ev_sha_expected in str(ws_check.cell(r_idx, 22).value or ""), "Col V missing evidence SHA-256"
    assert ws_check.cell(r_idx, 23).value == "2026-12-24", "Col W close_date mismatch"
    assert ws_check.cell(r_idx, 24).value == ws_check.cell(r_idx, 8).value == 8, "Col X opt_S != initial S"
    assert ws_check.cell(r_idx, 25).value == 2 and ws_check.cell(r_idx, 26).value == 2, "Col Y/Z mismatch"
    for col_i in (24, 25, 26):
        assert ws_check.cell(r_idx, col_i).number_format == "0", f"Col {col_i} integer format lost"
    assert str(ws_check.cell(r_idx, 27).value or "").startswith("=IF("), "Col AA native AP formula lost"

    # Verify source file untouched
    src_sha_after, _ = compute_file_sha256(src_xlsx)
    assert src_sha_before == src_sha_after, "Source DFMEA workbook was unexpectedly modified!"

    # Verify pending_updates.json schema & content
    pending_obj = json.loads(pending_path.read_text(encoding="utf-8"))
    assert pending_obj["schema"] == 1 and any(
        ev_sha_expected in str(it.get("evidence_sha256", "")) for it in pending_obj["items"]
    ), "pending_updates.json missing STR-09 evidence SHA-256 record"

    sc = receipt["validation"]["scorecard"]
    assert receipt["validation"]["errors"] == 0 and sc["pass_gate_90"], f"Validator gate failed: {sc}"

    print(
        f"SELF-TEST PASS [T2.2]: row=STR-09(R{r_idx}) | status=完成 | opt_S={receipt['after']['opt_s']}(invariant) "
        f"| O/D={receipt['after']['opt_o']}/{receipt['after']['opt_d']} -> AP={receipt['after']['opt_ap']} "
        f"| evidence_sha256={ev_sha_expected[:16]}... | validate_dfmea_5th=0 Error | score={sc['total_score']}/100 "
        f"| out={out_xlsx} | pending={pending_path}"
    )
    return 0


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    """Parse command-line arguments for close_evidence_receipt.py.

    :param argv: Optional argument vector (defaults to sys.argv[1:]).
    """
    parser = argparse.ArgumentParser(
        description="5th-Ed DFMEA Evidence Hash Closure Receipt Writer (T2.2)"
    )
    parser.add_argument("--self-test", action="store_true", help="Run built-in STR-09 closure self-test")
    parser.add_argument("--dfmea-xlsx", help="Read-only input DFMEA .xlsx path")
    parser.add_argument("--row-id", help="Target row ID (e.g. STR-09, OPT-02, or R17)")
    parser.add_argument("--evidence-file", help="Path to real non-empty evidence file on disk")
    parser.add_argument("--evidence-doc", help="Controlled report ID / document title")
    parser.add_argument("--close-date", help="Closure date in ISO format YYYY-MM-DD")
    parser.add_argument("--new-o", type=int, help="Post-closure Occurrence rating (1..10)")
    parser.add_argument("--new-d", type=int, help="Post-closure Detection rating (1..10)")
    parser.add_argument("--out", help="Output path for the new closed DFMEA .xlsx copy")
    parser.add_argument(
        "--pending-json",
        help="Optional path to .project/pending_updates.json closure audit summary",
    )
    parser.add_argument("--owners", help="Optional comma-separated allowed personal owner names")
    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> int:
    """CLI entry point for close_evidence_receipt.py.

    :param argv: Optional argument vector (defaults to sys.argv[1:]).
    """
    args = parse_args(argv)
    if args.self_test:
        src_p = Path(args.dfmea_xlsx) if args.dfmea_xlsx else DEFAULT_SELFTEST_XLSX
        ev_p = Path(args.evidence_file) if args.evidence_file else DEFAULT_SELFTEST_EVIDENCE
        missing_fix = [str(p) for p in (src_p, ev_p) if not p.is_file()]
        if missing_fix:
            print(
                f"ERROR: --self-test requires external fixtures ({missing_fix}). "
                "When skill/ is installed standalone without parent examples/, pass --dfmea-xlsx and --evidence-file.",
                file=sys.stderr,
            )
            return 2
        return run_self_test(src_p, ev_p)

    required = {
        "--dfmea-xlsx": args.dfmea_xlsx,
        "--row-id": args.row_id,
        "--evidence-file": args.evidence_file,
        "--evidence-doc": args.evidence_doc,
        "--close-date": args.close_date,
        "--new-o": args.new_o,
        "--new-d": args.new_d,
        "--out": args.out,
    }
    missing = [flag for flag, val in required.items() if val is None or val == ""]
    if missing:
        print(f"ERROR: Missing required arguments: {', '.join(missing)}", file=sys.stderr)
        return 2

    owners = {x.strip() for x in args.owners.split(",") if x.strip()} if args.owners else None
    receipt = close_evidence_receipt(
        dfmea_xlsx=Path(args.dfmea_xlsx),
        row_id=args.row_id,
        evidence_file=Path(args.evidence_file),
        evidence_doc=args.evidence_doc,
        close_date=args.close_date,
        new_o=args.new_o,
        new_d=args.new_d,
        out_xlsx=Path(args.out),
        pending_json=Path(args.pending_json) if args.pending_json else None,
        allowed_owners=owners,
    )
    print(json.dumps(receipt, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
