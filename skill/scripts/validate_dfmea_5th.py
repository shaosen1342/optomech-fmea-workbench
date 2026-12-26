#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Reusable AIAG-VDA 5th-Ed & Opto-Mechanical DFMEA Validator (v2.0).

Supports:
1. --self-test : Verify all 1000 (S,O,D) combinations of 5th-Ed Appendix 1 AP matrix.
2. --json <slice.json> [...] : Audit structured JSON DFMEA slices against 5th-Ed, IATF 16949 & optomech redlines.
3. --xlsx <workbook.xlsx> : Audit final Excel DFMEA workbook (formulas, S/O/D/AP, [QH], tabSelected hygiene).
4. --scorecard : Compute a 100-point IATF 16949 / AIAG-VDA DFMEA quality maturity scorecard.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple


_STRICT_INT_1_10_RE = re.compile(r"^(?:[1-9]|10)$")


def parse_rating_1_10(value: Any, label: str = "rating") -> int:
    """Strictly parse an AIAG-VDA 1..10 integer rating without silent truncation.

    Rejects booleans, floats (even integral-valued like 1.0 or 1.9), NaN/Inf,
    empty values, and out-of-range integers. Allows stripped ASCII integer
    strings matching '1'..'10' for compatibility with text-formatted cells.

    :param value: Raw rating value from JSON, Excel, or CLI.
    :param label: Diagnostic field label (e.g. 'S', 'O', 'D', 'new_o').
    """
    if isinstance(value, bool):
        raise ValueError(f"{label} must be integer 1..10 (bool rejected), got {value!r}")
    if isinstance(value, int):
        if 1 <= value <= 10:
            return value
        raise ValueError(f"{label} must be in 1..10, got {value!r}")
    if isinstance(value, str):
        cleaned = value.strip()
        if _STRICT_INT_1_10_RE.fullmatch(cleaned):
            return int(cleaned)
        raise ValueError(f"{label} must be integer string '1'..'10', got {value!r}")
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError(f"{label} must be finite integer 1..10, got {value!r}")
    raise ValueError(f"{label} must be integer 1..10 (non-integer rejected), got {value!r}")


def parse_xlsx_rating_1_10(value: Any, label: str = "rating") -> int:
    """Strictly parse an Excel worksheet rating cell as numeric integer 1..10.

    Rejects text strings like ``"1"`` because Excel comparison formulas treat
    text as greater than numbers (e.g. ``"1">=9`` evaluates to TRUE -> AP='H').

    :param value: Raw openpyxl cell value.
    :param label: Diagnostic field label.
    """
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValueError(f"{label} must be numeric Excel integer 1..10 (text/bool/float rejected), got {value!r}")
    if not (1 <= value <= 10):
        raise ValueError(f"{label} must be in 1..10, got {value!r}")
    return value


def ap_excel_formula(s_col: str, o_col: str, d_col: str, row_idx: int) -> str:
    """Build canonical native AIAG & VDA 5th-Ed Action Priority (AP) Excel formula.

    :param s_col: Column letter for Severity S (1-10).
    :param o_col: Column letter for Occurrence O (1-10).
    :param d_col: Column letter for Detection D (1-10).
    :param row_idx: 1-based worksheet row index.
    """
    s_ref, o_ref, d_ref = f"{s_col}{row_idx}", f"{o_col}{row_idx}", f"{d_col}{row_idx}"
    return (
        f'=IF(OR({s_ref}="",{o_ref}="",{d_ref}=""),"",'
        f'IF({s_ref}>=9,IF({o_ref}>=6,"H",IF({o_ref}>=4,IF({d_ref}>=2,"H","M"),'
        f'IF({o_ref}>=2,IF({d_ref}>=7,"H",IF({d_ref}>=5,"M","L")),"L"))),'
        f'IF({s_ref}>=7,IF({o_ref}>=8,"H",IF({o_ref}>=6,IF({d_ref}>=2,"H","M"),'
        f'IF({o_ref}>=4,IF({d_ref}>=7,"H","M"),IF({o_ref}>=2,IF({d_ref}>=5,"M","L"),"L")))),'
        f'IF({s_ref}>=4,IF({o_ref}>=8,IF({d_ref}>=5,"H","M"),IF({o_ref}>=6,IF({d_ref}>=2,"M","L"),'
        f'IF({o_ref}>=4,IF({d_ref}>=7,"M","L"),"L"))),'
        f'IF({s_ref}>=2,IF({o_ref}>=8,IF({d_ref}>=5,"M","L"),"L"),"L")))))'
    )


def _normalize_excel_formula(expr: str) -> str:
    """Normalize whitespace outside string literals, dollar anchors, and ASCII case.

    Preserves exact content inside double-quoted literals so ``" H "`` never
    compares equal to ``"H"``.

    :param expr: Excel formula string.
    """
    out: List[str] = []
    in_quote = False
    i = 0
    n = len(expr)
    while i < n:
        ch = expr[i]
        if ch == '"':
            out.append(ch)
            if in_quote and i + 1 < n and expr[i + 1] == '"':
                out.append('"')
                i += 2
                continue
            in_quote = not in_quote
        elif in_quote:
            out.append(ch)
        elif ch.isspace() or ch == "$":
            pass
        else:
            out.append(ch.upper())
        i += 1
    return "".join(out)


def is_valid_ap_formula(formula: Any, s_col: str, o_col: str, d_col: str, row_idx: int) -> bool:
    """Verify a cell holds the exact canonical 5th-Ed AP formula for the given row/columns.

    :param formula: Raw cell value read from openpyxl (data_only=False).
    :param s_col: Expected Severity column letter (e.g. 'H' or 'X').
    :param o_col: Expected Occurrence column letter (e.g. 'L' or 'Y').
    :param d_col: Expected Detection column letter (e.g. 'N' or 'Z').
    :param row_idx: 1-based worksheet row index.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return False
    expected = _normalize_excel_formula(ap_excel_formula(s_col, o_col, d_col, row_idx))
    actual = _normalize_excel_formula(formula)
    return actual == expected


def ensure_distinct_paths(output_path: Path, input_paths: Iterable[Path], label: str = "output") -> None:
    """Ensure an output path cannot overwrite any read-only input (including symlinks/hardlinks).

    :param output_path: Proposed output file path.
    :param input_paths: Read-only input file paths to protect.
    :param label: Diagnostic label for error messages.
    """
    out_resolved = Path(os.path.normcase(str(output_path.resolve())))
    out_exists = output_path.exists()
    for inp in input_paths:
        inp_resolved = Path(os.path.normcase(str(inp.resolve())))
        if out_resolved == inp_resolved:
            raise ValueError(f"Refusing in-place overwrite: {label} {output_path} resolves to protected input {inp}")
        if out_exists and inp.exists():
            try:
                if os.path.samefile(output_path, inp):
                    raise ValueError(f"Refusing in-place overwrite: {label} {output_path} shares file identity with {inp}")
            except OSError:
                pass


def calc_ap_5th(s: int, o: int, d: int) -> str:
    """Compute AIAG & VDA 5th Edition Action Priority (AP: H / M / L).

    :param s: Severity rating (1..10).
    :param o: Occurrence rating (1..10).
    :param d: Detection rating (1..10).
    """
    if not all(isinstance(v, int) and not isinstance(v, bool) and 1 <= v <= 10 for v in (s, o, d)):
        raise ValueError(f"S/O/D must be integers in 1..10, got ({s!r}, {o!r}, {d!r})")
    if s >= 9:
        if o >= 6:
            return "H"
        if o >= 4:
            return "H" if d >= 2 else "M"
        if o >= 2:
            return "H" if d >= 7 else ("M" if d >= 5 else "L")
        return "L"
    if s >= 7:
        if o >= 8:
            return "H"
        if o >= 6:
            return "H" if d >= 2 else "M"
        if o >= 4:
            return "H" if d >= 7 else "M"
        if o >= 2:
            return "M" if d >= 5 else "L"
        return "L"
    if s >= 4:
        if o >= 8:
            return "H" if d >= 5 else "M"
        if o >= 6:
            return "M" if d >= 2 else "L"
        if o >= 4:
            return "M" if d >= 7 else "L"
        return "L"
    if s >= 2:
        return "M" if (o >= 8 and d >= 5) else "L"
    return "L"


def is_quality_hazard(s: int, o: int) -> bool:
    """5th-Ed FMEA Guideline 2.1: S > 8 or (5 <= S <= 8 and 4 <= O <= 10).

    :param s: Severity rating (1..10).
    :param o: Occurrence rating (1..10).
    """
    return (s > 8) or (5 <= s <= 8 and 4 <= o <= 10)


def check_dual_angle_units(text: str, label: str) -> List[str]:
    """Verify angular tolerances/drifts report both mrad and Unicode arcsecond (″, U+2033).

    :param text: Text field to inspect.
    :param label: Diagnostic location label.
    """
    errs: List[str] = []
    if not text:
        return errs
    has_mrad = bool(re.search(r"\bmrad\b", text, flags=re.IGNORECASE))
    has_arcsec = "\u2033" in text
    if has_mrad and not has_arcsec:
        errs.append(f"{label}: contains 'mrad' without standard Unicode arcsecond '″' (U+2033)")
    if (has_arcsec or re.search(r"角秒|arcsec", text, flags=re.IGNORECASE)) and not has_mrad:
        errs.append(f"{label}: contains arcsecond ('″'/'角秒') without 'mrad'")
    return errs


BAD_TITLE_WORDS = ("部门", "工程师", "经理", "主管", "团队", "小组", "光学部", "结构部", "工艺部", "品质部")
PFMEA_BLAME_PATTERNS = r"(作业员粗心|工人漏装|员工忘记|工人操作失误|未按SOP操作|员工违规)"
DESIGN_ANCHOR_PATTERNS = (
    r"(设计|公差|间隙|防呆|防错|Poka-Yoke|倒角|清根|槽|沉孔|沉台|凸台|止口|牌号|材料|膜|图纸|BOM|规范|限位|刚度|热阻|CTE|收缩|挥发)"
)
PURE_DETECTION_VERBS = r"(开展.*试验|开展.*测试|抽检|全检|目视检查|实验验证)"


def check_iatf_semantic_antipatterns(row: Dict[str, Any]) -> Tuple[List[str], List[str]]:
    """Check AIAG-VDA / IATF 16949 semantic anti-patterns on a DFMEA row.

    :param row: Normalized DFMEA row dictionary.
    """
    errs: List[str] = []
    warns: List[str] = []
    rid = str(row.get("row_id", "?"))

    fe = str(row.get("fe") or "").strip()
    fm = str(row.get("fm") or "").strip()
    fc = str(row.get("fc") or "").strip()
    opt_pc = str(row.get("opt_pc") or "").strip()
    opt_dc = str(row.get("opt_dc") or "").strip()

    # 1. FE == FM tautology check
    if fe and fm and (fe == fm or (len(fe) < len(fm) and fe in fm)):
        errs.append(f"[{rid}] FE repeats FM without cascading to higher-level / end-user impact")

    # 2. PFMEA pure operator-error blame inside DFMEA FC without design anchor
    if re.search(PFMEA_BLAME_PATTERNS, fc) and not re.search(DESIGN_ANCHOR_PATTERNS, fc):
        errs.append(f"[{rid}] FC blames operator error (PFMEA scope) without tracing to design deficiency")

    # 3. Detection/inspection disguised as Prevention Action (opt_pc)
    if opt_pc not in ("", "无"):
        if re.search(PURE_DETECTION_VERBS, opt_pc) and not re.search(DESIGN_ANCHOR_PATTERNS, opt_pc):
            errs.append(f"[{rid}] opt_pc appears to contain only testing/inspection instead of design prevention")

    # 4. Vague function or vague detection warning
    focus_func = str(row.get("focus_func") or "").strip()
    if focus_func and len(focus_func) < 10:
        warns.append(f"[{rid}] focus_func is overly brief (<10 chars); include measurable criteria/units")
    if opt_dc not in ("", "无") and len(opt_dc) < 10:
        warns.append(f"[{rid}] opt_dc is overly brief (<10 chars); specify simulation/DVP&R test method")

    return errs, warns


def audit_row_dict(
    row: Dict[str, Any], allowed_owners: Optional[set[str]] = None
) -> Tuple[List[str], List[str]]:
    """Audit a single normalized DFMEA row dictionary against 5th-Ed, IATF 16949 & optomech rules.

    :param row: Normalized DFMEA row dictionary.
    :param allowed_owners: Optional whitelist of exact personal names for owner_name.
    """
    errs: List[str] = []
    warns: List[str] = []
    rid = str(row.get("row_id", "?"))
    try:
        s = parse_rating_1_10(row["s"], "s")
        o = parse_rating_1_10(row["o"], "o")
        d = parse_rating_1_10(row["d"], "d")
        exp_ap = calc_ap_5th(s, o, d)
    except Exception as exc:
        return [f"[{rid}] invalid initial S/O/D: {exc}"], warns

    ap = str(row.get("ap", "")).strip()
    if ap and ap != exp_ap:
        errs.append(f"[{rid}] initial AP={ap!r} mismatches 5th-Ed matrix expected {exp_ap!r} for ({s},{o},{d})")

    ftype = str(row.get("filter_type", ""))
    if is_quality_hazard(s, o) and "QH" not in ftype:
        errs.append(f"[{rid}] ({s},{o}) triggers Quality Hazard [QH] (Guideline 2.1) but filter_type={ftype!r}")
    if s >= 9 and "[S]" not in ftype:
        errs.append(f"[{rid}] S={s} safety/regulatory row must carry '[S]' in filter_type={ftype!r}")

    opt_pc = str(row.get("opt_pc") or "").strip()
    opt_dc = str(row.get("opt_dc") or "").strip()
    is_base_L = (exp_ap == "L" and opt_pc in ("", "无") and opt_dc in ("", "无"))

    if is_base_L:
        for k in ("owner_name", "target_date", "status", "opt_s", "opt_o", "opt_d", "opt_ap"):
            v = row.get(k)
            if v not in (None, ""):
                errs.append(f"[{rid}] baseline AP=L without actions must leave {k} blank per 3.19, got {v!r}")
        if not str(row.get("remark") or "").strip():
            errs.append(f"[{rid}] baseline AP=L row must explain review rationale in remark")
    else:
        if opt_pc in ("", "无") or opt_dc in ("", "无"):
            errs.append(f"[{rid}] AP={exp_ap} / action row must define concrete opt_pc and opt_dc")
        owner = str(row.get("owner_name") or "").strip()
        if not owner or any(w in owner for w in BAD_TITLE_WORDS) or "/" in owner:
            errs.append(f"[{rid}] owner_name must be a single personal name (no title/dept), got {owner!r}")
        elif allowed_owners and owner not in allowed_owners:
            errs.append(f"[{rid}] owner_name {owner!r} not in allowed owners {sorted(allowed_owners)}")
        try:
            os_ = parse_rating_1_10(row["opt_s"], "opt_s")
            oo = parse_rating_1_10(row["opt_o"], "opt_o")
            od = parse_rating_1_10(row["opt_d"], "opt_d")
            exp_oap = calc_ap_5th(os_, oo, od)
            if os_ != s:
                errs.append(f"[{rid}] opt_s={os_} != initial s={s} (Guideline 3.9.1 severity invariance)")
            oap = str(row.get("opt_ap", "")).strip()
            if oap and oap != exp_oap:
                errs.append(f"[{rid}] opt_ap={oap!r} != expected {exp_oap!r} for ({os_},{oo},{od})")
            if exp_oap == "H":
                errs.append(f"[{rid}] post-action AP remains 'H' for ({os_},{oo},{od})")
        except Exception as exc:
            errs.append(f"[{rid}] invalid post-action S/O/D: {exc}")

    sem_e, sem_w = check_iatf_semantic_antipatterns(row)
    errs.extend(sem_e)
    warns.extend(sem_w)

    full_txt = "\n".join(str(row.get(k, "") or "") for k in ("child_func", "fe", "fm", "fc", "opt_pc", "opt_dc", "remark"))
    if re.search(r"Von\s*Mises", full_txt, flags=re.IGNORECASE) and re.search(r"玻璃|透镜|棱镜|柱面镜|窗片", full_txt):
        if "严禁" not in full_txt and "非" not in full_txt and "不得" not in full_txt:
            errs.append(f"[{rid}] brittle optical glass references Von Mises instead of S1 principal tensile stress")
    for fld in ("child_func", "fm", "fc", "opt_pc", "opt_dc", "remark"):
        errs.extend(check_dual_angle_units(str(row.get(fld, "") or ""), f"[{rid}].{fld}"))
    return errs, warns


def compute_scorecard(rows: List[Dict[str, Any]], errs: List[str], warns: List[str], has_4_sheets: bool) -> Dict[str, Any]:
    """Compute a 100-point DFMEA Quality Maturity Scorecard across 5 IATF 16949 dimensions.

    :param rows: List of normalized DFMEA row dictionaries.
    :param errs: Total compliance error list.
    :param warns: Total semantic warning list.
    :param has_4_sheets: Whether workbook includes block-diagram and special-characteristics tabs.
    """
    if not rows:
        return {
            "total_score": 0.0,
            "pass_gate_90": False,
            "dimensions": {
                "1_5th_ed_ap_and_redline_compliance_25": 0.0,
                "2_quantitative_function_and_dof_units_20": 0.0,
                "3_design_poka_yoke_and_dvpr_evidence_20": 0.0,
                "4_ap_H_and_QH_closure_to_L_20": 0.0,
                "5_block_diagram_and_anti_hallucination_15": 0.0,
            },
            "row_count": 0,
            "qh_closed": "0/0",
            "invalid_rating_rows": 0,
        }

    n = len(rows)
    # 1. 5th-Ed Rule & AP Matrix Compliance (25 pts)
    s_compliance = max(0.0, 25.0 - 5.0 * len(errs) - 1.0 * len(warns))

    # 2. Quantitative Engineering & Unit Rigor (20 pts: rows containing explicit units mm/μm/mrad/°C/MPa/%/dB)
    unit_pat = re.compile(r"(mm|μm|mrad|\u2033|°C|MPa|K/W|%|dB|nm|N\b)")
    quant_rows = sum(
        1 for r in rows if unit_pat.search(str(r.get("focus_func", "")) + " " + str(r.get("child_func", "")) + " " + str(r.get("fm", "")))
    )
    s_quant = round(20.0 * (quant_rows / n), 1)

    # 3. Design Poka-Yoke & PoF Prevention Depth (20 pts: action rows with concrete design anchors & evidence)
    act_rows = [r for r in rows if str(r.get("opt_pc") or "").strip() not in ("", "无")]
    if act_rows:
        poka_rows = sum(
            1 for r in act_rows if re.search(DESIGN_ANCHOR_PATTERNS, str(r.get("opt_pc", ""))) and str(r.get("evidence") or "").strip()
        )
        s_poka = round(20.0 * (poka_rows / len(act_rows)), 1)
    else:
        s_poka = 0.0

    # 4. High-Risk & Quality Hazard Closure Rate (20 pts: all initial H and [QH] reduced to L)
    closed_ok = 0
    qh_total = 0
    invalid_rating_rows = 0
    for r in rows:
        try:
            s = parse_rating_1_10(r["s"], "s")
            o = parse_rating_1_10(r["o"], "o")
            d = parse_rating_1_10(r["d"], "d")
        except Exception:
            invalid_rating_rows += 1
            continue
        if calc_ap_5th(s, o, d) == "H" or is_quality_hazard(s, o):
            qh_total += 1
            try:
                os_ = parse_rating_1_10(r["opt_s"], "opt_s")
                oo = parse_rating_1_10(r["opt_o"], "opt_o")
                od = parse_rating_1_10(r["opt_d"], "opt_d")
                if calc_ap_5th(os_, oo, od) == "L":
                    closed_ok += 1
            except Exception:
                pass
    s_closure = 0.0 if invalid_rating_rows > 0 else round(20.0 * (closed_ok / max(qh_total, 1)), 1)

    # 5. Ecosystem Traceability (Block Diagram + Special Characteristics + Review Tags) (15 pts)
    has_review_markers = any(
        re.search(r"\[需(?:图纸/规格书|图纸|规格书|材料库|供应商|镀膜厂|胶水规格书)?复核", str(r.get("fc", "")) + str(r.get("opt_pc", "")))
        for r in rows
    )
    s_eco = (10.0 if has_4_sheets else 5.0) + (5.0 if has_review_markers else 0.0)

    total = round(s_compliance + s_quant + s_poka + s_closure + s_eco, 1)
    return {
        "total_score": total,
        "pass_gate_90": total >= 90.0 and len(errs) == 0 and invalid_rating_rows == 0,
        "dimensions": {
            "1_5th_ed_ap_and_redline_compliance_25": s_compliance,
            "2_quantitative_function_and_dof_units_20": s_quant,
            "3_design_poka_yoke_and_dvpr_evidence_20": s_poka,
            "4_ap_H_and_QH_closure_to_L_20": s_closure,
            "5_block_diagram_and_anti_hallucination_15": s_eco,
        },
        "row_count": len(rows),
        "qh_closed": f"{closed_ok}/{qh_total}",
        "invalid_rating_rows": invalid_rating_rows,
    }


def audit_xlsx(
    xlsx_path: Path, allowed_owners: Optional[set[str]] = None
) -> Tuple[List[str], List[str], List[Dict[str, Any]], bool]:
    """Audit a populated Enterprise 5th-Ed DFMEA Excel workbook (.xlsx).

    :param xlsx_path: Path to the target .xlsx deliverable.
    :param allowed_owners: Optional whitelist of exact personal names for column S.
    """
    import openpyxl

    errs: List[str] = []
    warns: List[str] = []
    extracted_rows: List[Dict[str, Any]] = []
    if not xlsx_path.is_file():
        return [f"File not found: {xlsx_path}"], warns, extracted_rows, False

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for zname in zf.namelist():
            if zname.startswith("xl/worksheets/sheet") and zname.endswith(".xml"):
                xml_txt = zf.read(zname).decode("utf-8", errors="ignore")
                if r"*\[S\]*" in xml_txt:
                    errs.append(f"{zname}: contains escaped '*\\[S\\]*' in COUNTIF (Excel treats backslash literally)")

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    if "DFMEA表格" not in wb.sheetnames or "DFMEA检查清单" not in wb.sheetnames:
        return [f"Missing required template sheets in {wb.sheetnames}"], warns, extracted_rows, False

    has_4_sheets = len(wb.sheetnames) >= 4
    tab_sel = [bool(s.views.sheetView[0].tabSelected) for s in wb.worksheets]
    if sum(tab_sel) > 1:
        errs.append(f"Excel [Group] hazard: multiple sheets have tabSelected=True ({tab_sel})")

    ws = wb["DFMEA表格"]
    if ws.views.sheetView[0].topLeftCell not in (None, "A1"):
        errs.append(f"DFMEA表格 topLeftCell={ws.views.sheetView[0].topLeftCell!r} (should be 'A1' for clean freeze_panes)")

    for r in range(10, ws.max_row + 1):
        if all(ws.cell(r, c).value in (None, "") for c in range(1, 15)):
            continue
        o_val = ws.cell(r, 15).value
        aa_val = ws.cell(r, 27).value
        if not is_valid_ap_formula(o_val, "H", "L", "N", r):
            errs.append(
                f"Row {r} Col O: AP formula mismatch (expected canonical 5th-Ed AP formula referencing H{r}/L{r}/N{r}), "
                f"got {str(o_val or '')[:60]!r}"
            )
        if not is_valid_ap_formula(aa_val, "X", "Y", "Z", r):
            errs.append(
                f"Row {r} Col AA: post-AP formula mismatch (expected canonical 5th-Ed AP formula referencing X{r}/Y{r}/Z{r}), "
                f"got {str(aa_val or '')[:60]!r}"
            )
        for col_idx in (8, 12, 14, 24, 25, 26):
            nf = str(ws.cell(r, col_idx).number_format or "")
            if any(tok in nf.lower() for tok in ("yy", "mm", "dd")):
                errs.append(f"Row {r} Col {col_idx}: date number_format={nf!r} corrupts 1-10 integer score")

        for col_idx, lbl in ((8, "S"), (12, "O"), (14, "D")):
            raw_v = ws.cell(r, col_idx).value
            try:
                parse_xlsx_rating_1_10(raw_v, f"R{r}.{lbl}")
            except ValueError as exc:
                errs.append(f"Row {r} Col {col_idx} ({lbl}): {exc}")
        for col_idx, lbl in ((24, "opt_S"), (25, "opt_O"), (26, "opt_D")):
            raw_v = ws.cell(r, col_idx).value
            if raw_v not in (None, ""):
                try:
                    parse_xlsx_rating_1_10(raw_v, f"R{r}.{lbl}")
                except ValueError as exc:
                    errs.append(f"Row {r} Col {col_idx} ({lbl}): {exc}")

        rdict = {
            "row_id": f"R{r}",
            "parent_func": ws.cell(r, 4).value,
            "focus_func": ws.cell(r, 5).value,
            "child_func": ws.cell(r, 6).value,
            "fe": ws.cell(r, 7).value,
            "s": ws.cell(r, 8).value,
            "fm": ws.cell(r, 9).value,
            "fc": ws.cell(r, 10).value,
            "o": ws.cell(r, 12).value,
            "d": ws.cell(r, 14).value,
            "ap": "",
            "filter_type": ws.cell(r, 16).value,
            "opt_pc": ws.cell(r, 17).value,
            "opt_dc": ws.cell(r, 18).value,
            "owner_name": ws.cell(r, 19).value,
            "target_date": ws.cell(r, 20).value,
            "status": ws.cell(r, 21).value,
            "evidence": ws.cell(r, 22).value,
            "opt_s": ws.cell(r, 24).value,
            "opt_o": ws.cell(r, 25).value,
            "opt_d": ws.cell(r, 26).value,
            "opt_ap": "",
            "remark": ws.cell(r, 28).value,
        }
        extracted_rows.append(rdict)
        re_e, re_w = audit_row_dict(rdict, allowed_owners=allowed_owners)
        errs.extend(re_e)
        warns.extend(re_w)

    if not extracted_rows:
        errs.append("DFMEA表格 has 0 populated data rows starting at row 10")

    ws_chk = wb["DFMEA检查清单"]
    checked = sum(1 for r in range(4, 14) if str(ws_chk.cell(r, 3).value or "").strip() != "")
    if checked < 10:
        errs.append(f"DFMEA检查清单 only populated {checked}/10 items in rows 4..13")
    return errs, warns, extracted_rows, has_4_sheets


def _reference_ap_oracle(s: int, o: int, d: int) -> str:
    """Independent lookup-table oracle for AIAG-VDA 5th-Ed Appendix 1 AP matrix."""
    # Map (s_band, o_band) -> (min_d_for_H, min_d_for_M); None means never reaches that level
    s_band = 3 if s >= 9 else (2 if s >= 7 else (1 if s >= 4 else (0 if s >= 2 else -1)))
    if s_band == -1:
        return "L"
    o_band = 4 if o >= 8 else (3 if o >= 6 else (2 if o >= 4 else (1 if o >= 2 else 0)))
    rules: Dict[Tuple[int, int], Tuple[Optional[int], Optional[int]]] = {
        (3, 4): (1, 1), (3, 3): (1, 1), (3, 2): (2, 1), (3, 1): (7, 5), (3, 0): (None, None),
        (2, 4): (1, 1), (2, 3): (2, 1), (2, 2): (7, 1), (2, 1): (None, 5), (2, 0): (None, None),
        (1, 4): (5, 1), (1, 3): (None, 2), (1, 2): (None, 7), (1, 1): (None, None), (1, 0): (None, None),
        (0, 4): (None, 5), (0, 3): (None, None), (0, 2): (None, None), (0, 1): (None, None), (0, 0): (None, None),
    }
    h_min, m_min = rules[(s_band, o_band)]
    if h_min is not None and d >= h_min:
        return "H"
    if m_min is not None and d >= m_min:
        return "M"
    return "L"


def run_self_test() -> int:
    """Cell-by-cell verify all 1000 (S,O,D) combinations plus strict parser & formula gates."""
    counts = {"H": 0, "M": 0, "L": 0}
    mismatches: List[str] = []
    for s in range(1, 11):
        for o in range(1, 11):
            for d in range(1, 11):
                got = calc_ap_5th(s, o, d)
                exp = _reference_ap_oracle(s, o, d)
                if got != exp:
                    mismatches.append(f"({s},{o},{d}): got {got}, expected {exp}")
                counts[got] += 1
    assert not mismatches, f"AP cell mismatches: {mismatches[:10]}"
    assert sum(counts.values()) == 1000 and counts == {"H": 318, "M": 214, "L": 468}, f"Unexpected matrix counts: {counts}"

    # Verify strict rating parser rejects booleans, floats, NaN/Inf, out-of-range
    for bad in (1.9, 1.0, True, False, float("nan"), float("inf"), 0, 11, "", "9.0", None):
        try:
            parse_rating_1_10(bad, "test")
            raise AssertionError(f"parse_rating_1_10 should have rejected {bad!r}")
        except ValueError:
            pass
    assert parse_rating_1_10(9, "s") == 9 and parse_rating_1_10("10", "s") == 10

    # Verify AP formula validator rejects spoofed =IF(1,"L","L") and wrong row refs
    good_f = ap_excel_formula("H", "L", "N", 10)
    assert is_valid_ap_formula(good_f, "H", "L", "N", 10)
    assert is_valid_ap_formula(good_f.replace("H10", "$H$10"), "H", "L", "N", 10)
    assert not is_valid_ap_formula('=IF(1,"L","L")', "H", "L", "N", 10)
    assert not is_valid_ap_formula(good_f.replace('"H"', '" H "'), "H", "L", "N", 10)
    assert not is_valid_ap_formula(ap_excel_formula("H", "L", "N", 11), "H", "L", "N", 10)

    # Verify key spot-cells explicitly
    assert calc_ap_5th(9, 6, 1) == "H" and calc_ap_5th(9, 4, 1) == "M" and calc_ap_5th(9, 4, 2) == "H"
    print(f"SELF-TEST PASS: 1000/1000 5th-Ed AP cells matched oracle {counts}; strict parser & formula gates OK")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="5th-Ed Opto-Mechanical DFMEA / DFMA Validator v2.0")
    parser.add_argument("--self-test", action="store_true", help="Run 1000-cell 5th-Ed AP matrix self-test")
    parser.add_argument("--json", nargs="*", help="JSON slice paths to validate")
    parser.add_argument("--xlsx", help="Final DFMEA .xlsx path to validate")
    parser.add_argument("--owners", help="Comma-separated allowed personal names")
    parser.add_argument("--scorecard", action="store_true", help="Compute 100-pt scorecard and enforce >=90 delivery gate")
    parser.add_argument("--scorecard-advisory", action="store_true", help="Print 100-pt scorecard without failing on <90")
    args = parser.parse_args()

    owners = {x.strip() for x in args.owners.split(",") if x.strip()} if args.owners else None
    if args.self_test:
        rc = run_self_test()
        if not args.json and not args.xlsx:
            return rc

    errors: List[str] = []
    warnings: List[str] = []
    artifact_scorecards: List[Tuple[str, Dict[str, Any]]] = []

    if args.json:
        for jp in args.json:
            slice_rows: List[Dict[str, Any]] = []
            slice_errs: List[str] = []
            slice_warns: List[str] = []
            data = json.loads(Path(jp).read_text(encoding="utf-8"))
            rows_in = data.get("rows") if isinstance(data, dict) else None
            if not isinstance(rows_in, list) or not rows_in:
                slice_errs.append(f"JSON slice has 0 rows or missing 'rows' list: {jp}")
            else:
                for row in rows_in:
                    slice_rows.append(row)
                    re_e, re_w = audit_row_dict(row, allowed_owners=owners)
                    slice_errs.extend(re_e)
                    slice_warns.extend(re_w)
            errors.extend(slice_errs)
            warnings.extend(slice_warns)
            if args.scorecard or args.scorecard_advisory:
                sc_json = compute_scorecard(slice_rows, slice_errs, slice_warns, has_4_sheets=False)
                label = f"json:{Path(jp).name}" if len(args.json) > 1 else "json"
                artifact_scorecards.append((label, sc_json))

    if args.xlsx:
        xe, xw, xrows, has_4_sheets = audit_xlsx(Path(args.xlsx), allowed_owners=owners)
        errors.extend(xe)
        warnings.extend(xw)
        if args.scorecard or args.scorecard_advisory:
            sc_xlsx = compute_scorecard(xrows, xe, xw, has_4_sheets=has_4_sheets)
            artifact_scorecards.append(("xlsx", sc_xlsx))

    if args.scorecard or args.scorecard_advisory:
        if len(artifact_scorecards) == 1:
            print("SCORECARD:", json.dumps(artifact_scorecards[0][1], ensure_ascii=False, indent=2))
        else:
            out_sc = {name: sc_obj for name, sc_obj in artifact_scorecards}
            print("SCORECARD:", json.dumps(out_sc, ensure_ascii=False, indent=2))

    if warnings:
        print(f"WARNINGS ({len(warnings)}):")
        for w in warnings[:20]:
            print(" !", w)

    if errors:
        print(f"AUDIT FAILED ({len(errors)} errors):")
        for e in errors[:40]:
            print(" -", e)
        return 1
    if args.scorecard:
        if not artifact_scorecards:
            print("AUDIT FAILED (scorecard gate requires at least one --json or --xlsx input)")
            return 1
        failed_gates = [(n, sc["total_score"]) for n, sc in artifact_scorecards if not sc["pass_gate_90"]]
        if failed_gates:
            print(f"AUDIT FAILED (scorecard gate < 90 or uncomputable: {failed_gates})")
            return 1
    print("AUDIT PASS (0 errors)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
