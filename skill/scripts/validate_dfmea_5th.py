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
import re
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def calc_ap_5th(s: int, o: int, d: int) -> str:
    """Compute AIAG & VDA 5th Edition Action Priority (AP: H / M / L).

    :param s: Severity rating (1..10).
    :param o: Occurrence rating (1..10).
    :param d: Detection rating (1..10).
    """
    if not all(isinstance(v, int) and 1 <= v <= 10 for v in (s, o, d)):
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
        s, o, d = int(row["s"]), int(row["o"]), int(row["d"])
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
            os_, oo, od = int(row["opt_s"]), int(row["opt_o"]), int(row["opt_d"])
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
    n = max(len(rows), 1)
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
    na = max(len(act_rows), 1)
    poka_rows = sum(
        1 for r in act_rows if re.search(DESIGN_ANCHOR_PATTERNS, str(r.get("opt_pc", ""))) and str(r.get("evidence") or "").strip()
    )
    s_poka = round(20.0 * (poka_rows / na), 1)

    # 4. High-Risk & Quality Hazard Closure Rate (20 pts: all initial H and [QH] reduced to L)
    closed_ok = 0
    qh_total = 0
    for r in rows:
        s, o, d = int(r["s"]), int(r["o"]), int(r["d"])
        if calc_ap_5th(s, o, d) == "H" or is_quality_hazard(s, o):
            qh_total += 1
            try:
                if calc_ap_5th(int(r["opt_s"]), int(r["opt_o"]), int(r["opt_d"])) == "L":
                    closed_ok += 1
            except Exception:
                pass
    s_closure = round(20.0 * (closed_ok / max(qh_total, 1)), 1)

    # 5. Ecosystem Traceability (Block Diagram + Special Characteristics + Review Tags) (15 pts)
    has_review_markers = any(
        re.search(r"\[需(?:图纸/规格书|图纸|规格书|材料库|供应商|镀膜厂|胶水规格书)?复核", str(r.get("fc", "")) + str(r.get("opt_pc", "")))
        for r in rows
    )
    s_eco = (10.0 if has_4_sheets else 5.0) + (5.0 if has_review_markers else 0.0)

    total = round(s_compliance + s_quant + s_poka + s_closure + s_eco, 1)
    return {
        "total_score": total,
        "pass_gate_90": total >= 90.0 and len(errs) == 0,
        "dimensions": {
            "1_5th_ed_ap_and_redline_compliance_25": s_compliance,
            "2_quantitative_function_and_dof_units_20": s_quant,
            "3_design_poka_yoke_and_dvpr_evidence_20": s_poka,
            "4_ap_H_and_QH_closure_to_L_20": s_closure,
            "5_block_diagram_and_anti_hallucination_15": s_eco,
        },
        "row_count": len(rows),
        "qh_closed": f"{closed_ok}/{qh_total}",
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
        o_val = str(ws.cell(r, 15).value or "")
        aa_val = str(ws.cell(r, 27).value or "")
        if not o_val.startswith("=IF("):
            errs.append(f"Row {r} Col O: expected native '=IF(...)' AP formula, got {o_val[:30]!r}")
        if not aa_val.startswith("=IF("):
            errs.append(f"Row {r} Col AA: expected native '=IF(...)' post-AP formula, got {aa_val[:30]!r}")
        for col_idx in (8, 12, 14, 24, 25, 26):
            nf = str(ws.cell(r, col_idx).number_format or "")
            if any(tok in nf.lower() for tok in ("yy", "mm", "dd")):
                errs.append(f"Row {r} Col {col_idx}: date number_format={nf!r} corrupts 1-10 integer score")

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


def run_self_test() -> int:
    """Exhaustively verify all 1000 (S,O,D) combinations of 5th-Ed AP matrix."""
    counts = {"H": 0, "M": 0, "L": 0}
    for s in range(1, 11):
        for o in range(1, 11):
            for d in range(1, 11):
                counts[calc_ap_5th(s, o, d)] += 1
    assert sum(counts.values()) == 1000 and counts == {"H": 318, "M": 214, "L": 468}, f"Unexpected matrix counts: {counts}"
    print(f"SELF-TEST PASS: 1000/1000 5th-Ed AP combinations verified {counts}")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="5th-Ed Opto-Mechanical DFMEA / DFMA Validator v2.0")
    parser.add_argument("--self-test", action="store_true", help="Run 1000-cell 5th-Ed AP matrix self-test")
    parser.add_argument("--json", nargs="*", help="JSON slice paths to validate")
    parser.add_argument("--xlsx", help="Final DFMEA .xlsx path to validate")
    parser.add_argument("--owners", help="Comma-separated allowed personal names")
    parser.add_argument("--scorecard", action="store_true", help="Print 100-pt IATF 16949 DFMEA maturity scorecard")
    args = parser.parse_args()

    owners = {x.strip() for x in args.owners.split(",") if x.strip()} if args.owners else None
    if args.self_test:
        rc = run_self_test()
        if not args.json and not args.xlsx:
            return rc

    errors: List[str] = []
    warnings: List[str] = []
    all_rows: List[Dict[str, Any]] = []
    has_4_sheets = False

    if args.json:
        for jp in args.json:
            data = json.loads(Path(jp).read_text(encoding="utf-8"))
            for row in data.get("rows", []):
                all_rows.append(row)
                re_e, re_w = audit_row_dict(row, allowed_owners=owners)
                errors.extend(re_e)
                warnings.extend(re_w)
    if args.xlsx:
        xe, xw, xrows, has_4_sheets = audit_xlsx(Path(args.xlsx), allowed_owners=owners)
        errors.extend(xe)
        warnings.extend(xw)
        if not all_rows:
            all_rows = xrows

    if args.scorecard and all_rows:
        sc = compute_scorecard(all_rows, errors, warnings, has_4_sheets)
        print("SCORECARD:", json.dumps(sc, ensure_ascii=False, indent=2))

    if warnings:
        print(f"WARNINGS ({len(warnings)}):")
        for w in warnings[:20]:
            print(" !", w)

    if errors:
        print(f"AUDIT FAILED ({len(errors)} errors):")
        for e in errors[:40]:
            print(" -", e)
        return 1
    print("AUDIT PASS (0 errors)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
