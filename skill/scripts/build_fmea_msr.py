#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AIAG & VDA 5th-Ed Supplemental FMEA-MSR (Monitoring & System Response) Engine.

Implements:
1. Exact AIAG & VDA FMEA-MSR Action Priority matrix (Appendix Table C3.4, S x F x M -> H / M / L)
   with 1000/1000 exhaustive verification and native Excel =IF(...) formula equivalence check.
2. AIAG-VDA FMEA-MSR mitigated severity rule: S_eff = S_mit when M == 1, else S_init.
3. 2-sheet Excel deliverable generator:
   - Sheet 1: FMEA-MSR补充分析表 (native S_eff & AP-MSR formulas + H/M/L conditional formatting)
   - Sheet 2: MSR风险看板与安全状态定义 (COUNTIF/COUNTA live KPI dashboard + Safe State/FTTI table + Table C3.4 spec)
4. Strict openpyxl view hygiene (tabSelected only on Sheet 1, topLeftCell="A1", single wb.save +
   shutil.copy2 archive copy with SHA-256 bit-exact assertion).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import shutil
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_LIB_PATH = SKILL_ROOT / "resources" / "fmea_msr_mechatronics_library.json"

# Expected Table C3.4 distribution across all 1000 (S, F, M) triples
EXPECTED_MSR_AP_COUNTS = {"H": 180, "M": 228, "L": 592}


def calc_ap_msr(s: int, f: int, m: int) -> str:
    """Compute AIAG & VDA Supplemental FMEA-MSR Action Priority (Table C3.4: H / M / L).

    :param s: Effective Severity rating (1..10; S_mit if M==1 else S_init).
    :param f: Frequency rating of failure cause during customer operation (1..10).
    :param m: Monitoring & System Response effectiveness rating (1..10).
    """
    if not all(isinstance(v, int) and not isinstance(v, bool) and 1 <= v <= 10 for v in (s, f, m)):
        raise ValueError(f"S/F/M must be integers in 1..10, got ({s!r}, {f!r}, {m!r})")
    if s >= 9:
        if f >= 7:
            return "H"
        if f >= 5:
            return "H" if m >= 6 else "M"
        if f >= 2:
            return "M" if m >= 7 else "L"
        return "L"
    if s >= 7:
        if f >= 7:
            return "H" if m >= 7 else "M"
        if f >= 2:
            return "M" if m >= 7 else "L"
        return "L"
    if s >= 4:
        if f >= 7:
            return "H" if m >= 7 else "M"
        if f >= 5:
            return "M" if m >= 7 else "L"
        return "L"
    return "L"


def effective_severity_msr(s_init: int, s_mit: int, m: int) -> int:
    """Apply AIAG-VDA FMEA-MSR mitigated severity rule (S_mit only when M == 1).

    :param s_init: Unmitigated initial hazard severity (1..10).
    :param s_mit: Mitigated severity after safe-state response within FTTI (1..10).
    :param m: Monitoring effectiveness rating (1..10).
    """
    if not all(isinstance(v, int) and not isinstance(v, bool) and 1 <= v <= 10 for v in (s_init, s_mit, m)):
        raise ValueError(f"Invalid S_init/S_mit/M values: ({s_init!r}, {s_mit!r}, {m!r})")
    if s_mit > s_init:
        raise ValueError(f"Mitigated severity S_mit={s_mit} cannot exceed S_init={s_init}")
    return s_mit if m == 1 else s_init


def effective_severity_excel_formula(s_init_col: str, s_mit_col: str, m_col: str, row_idx: int) -> str:
    """Build native Excel formula for AIAG-VDA FMEA-MSR effective severity S_eff.

    :param s_init_col: Column letter for unmitigated initial severity S_init.
    :param s_mit_col: Column letter for mitigated severity S_mit.
    :param m_col: Column letter for Monitoring rating M.
    :param row_idx: 1-based worksheet row index.
    """
    si = f"{s_init_col}{row_idx}"
    sm = f"{s_mit_col}{row_idx}"
    mc = f"{m_col}{row_idx}"
    return f'=IF(OR({si}="",{mc}=""),"",IF({mc}=1,{sm},{si}))'


def ap_msr_excel_formula(s_col: str, f_col: str, m_col: str, row_idx: int) -> str:
    """Build native Excel =IF(...) formula for AIAG-VDA Table C3.4 FMEA-MSR AP.

    :param s_col: Column letter for effective Severity S_eff (1..10).
    :param f_col: Column letter for Frequency F (1..10).
    :param m_col: Column letter for Monitoring M (1..10).
    :param row_idx: 1-based worksheet row index.
    """
    S = f"{s_col}{row_idx}"
    F = f"{f_col}{row_idx}"
    M = f"{m_col}{row_idx}"
    return (
        f'=IF(OR({S}="",{F}="",{M}=""),"",'
        f'IF({S}>=9,IF({F}>=7,"H",IF({F}>=5,IF({M}>=6,"H","M"),IF({F}>=2,IF({M}>=7,"M","L"),"L"))),'
        f'IF({S}>=7,IF({F}>=7,IF({M}>=7,"H","M"),IF({F}>=2,IF({M}>=7,"M","L"),"L")),'
        f'IF({S}>=4,IF({F}>=7,IF({M}>=7,"H","M"),IF({F}>=5,IF({M}>=7,"M","L"),"L")),'
        f'"L"))))'
    )


def eval_excel_if_formula(formula: str, cell_values: Dict[str, Any]) -> Any:
    """Evaluate a pure Excel =IF/OR formula string in Python for self-test verification.

    :param formula: Excel formula string starting with '='.
    :param cell_values: Mapping from A1 cell references (e.g., 'S5') to values.
    """
    expr = formula.strip()
    if expr.startswith("="):
        expr = expr[1:]

    def parse_args(arg_str: str) -> List[str]:
        """Split top-level comma-separated Excel function arguments.

        :param arg_str: Raw argument substring inside parentheses.
        """
        parts: List[str] = []
        depth = 0
        in_str = False
        buf: List[str] = []
        for ch in arg_str:
            if ch == '"':
                in_str = not in_str
                buf.append(ch)
            elif not in_str and ch == "(":
                depth += 1
                buf.append(ch)
            elif not in_str and ch == ")":
                depth -= 1
                buf.append(ch)
            elif not in_str and depth == 0 and ch == ",":
                parts.append("".join(buf).strip())
                buf = []
            else:
                buf.append(ch)
        if buf:
            parts.append("".join(buf).strip())
        return parts

    def eval_node(node: str) -> Any:
        """Recursively evaluate a single Excel expression node.

        :param node: Expression token or function call string.
        """
        node = node.strip()
        if node.startswith('"') and node.endswith('"'):
            return node[1:-1]
        if node.startswith("IF(") and node.endswith(")"):
            cond_s, true_s, false_s = parse_args(node[3:-1])
            return eval_node(true_s) if eval_node(cond_s) else eval_node(false_s)
        if node.startswith("OR(") and node.endswith(")"):
            return any(eval_node(a) for a in parse_args(node[3:-1]))
        for op in (">=", "<=", "<>", "=", ">", "<"):
            if op in node:
                lhs_s, rhs_s = node.split(op, 1)
                lhs, rhs = eval_node(lhs_s), eval_node(rhs_s)
                if op == ">=":
                    return lhs >= rhs
                if op == "<=":
                    return lhs <= rhs
                if op == "<>":
                    return lhs != rhs
                if op == "=":
                    return lhs == rhs
                if op == ">":
                    return lhs > rhs
                if op == "<":
                    return lhs < rhs
        if node in cell_values:
            return cell_values[node]
        return int(node)

    return eval_node(expr)


def estimate_row_height(text_width_pairs: List[Tuple[str, float]], min_h: float = 34.0) -> float:
    """Estimate wrapped Excel row height in points for CJK/ASCII mixed strings.

    :param text_width_pairs: List of (cell_text, column_width_chars) pairs.
    :param min_h: Minimum row height in points.
    """
    max_lines = 1
    for txt, col_w in text_width_pairs:
        if not txt:
            continue
        eff_w = max(col_w - 2.0, 8.0)
        lines = 0
        for para in str(txt).splitlines() or [""]:
            cjk = sum(1 for ch in para if ord(ch) > 127)
            asc = len(para) - cjk
            visual_len = cjk * 1.9 + asc * 1.0
            lines += max(1, math.ceil(visual_len / eff_w))
        max_lines = max(max_lines, lines)
    return max(min_h, max_lines * 14.5 + 8.0)


def load_msr_library(lib_path: Path) -> Dict[str, Any]:
    """Load and validate the FMEA-MSR mechatronics library JSON file.

    :param lib_path: Path to fmea_msr_mechatronics_library.json.
    """
    data = json.loads(lib_path.read_text(encoding="utf-8-sig"))
    items = data.get("msr_items", [])
    if len(items) < 8:
        raise ValueError(f"Library must contain >= 8 MSR chains, got {len(items)}")
    required_keys = {
        "msr_id", "linked_dfmea_ids", "subsystem", "focus_element", "child_element",
        "operating_function", "fe_init", "s_init", "fm", "fc", "ftti", "safe_state",
        "fe_mit", "s_mit", "curr_pc", "f_init", "curr_monitoring", "m_init",
        "filter_type", "opt_pc", "opt_monitoring", "owner_name", "ee_sw_review",
        "target_date", "status", "evidence", "opt_f", "opt_m", "remark",
    }
    seen_ids = set()
    for it in items:
        missing = required_keys - set(it.keys())
        if missing:
            raise ValueError(f"[{it.get('msr_id', '?')}] missing keys: {sorted(missing)}")
        mid = it["msr_id"]
        if mid in seen_ids:
            raise ValueError(f"Duplicate msr_id: {mid}")
        seen_ids.add(mid)
        s_eff_init = effective_severity_msr(int(it["s_init"]), int(it["s_mit"]), int(it["m_init"]))
        calc_ap_msr(s_eff_init, int(it["f_init"]), int(it["m_init"]))
        s_eff_opt = effective_severity_msr(int(it["s_init"]), int(it["s_mit"]), int(it["opt_m"]))
        opt_ap = calc_ap_msr(s_eff_opt, int(it["opt_f"]), int(it["opt_m"]))
        if opt_ap == "H":
            raise ValueError(f"[{mid}] post-optimization AP-MSR remains H")
        if "需电控/软件负责人复核" not in str(it["ee_sw_review"]):
            raise ValueError(f"[{mid}] ee_sw_review must tag '需电控/软件负责人复核'")
        if "[需规格书复核]" not in str(it["ftti"]):
            raise ValueError(f"[{mid}] ftti must tag '[需规格书复核]'")
        # Dual angle unit guard if mrad or arcsec ever appears
        full_txt = " ".join(str(it[k]) for k in required_keys if isinstance(it[k], str))
        has_mrad = bool(re.search(r"\bmrad\b", full_txt, flags=re.IGNORECASE))
        has_arcsec = "\u2033" in full_txt
        if has_mrad != has_arcsec:
            raise ValueError(f"[{mid}] angle units must specify both 'mrad' and '″' (U+2033)")
    return data


def run_self_test(lib_path: Path) -> Dict[str, Any]:
    """Run exhaustive 1000-cell MSR AP matrix, Excel formula equivalence, monotonicity, and library checks.

    :param lib_path: Path to fmea_msr_mechatronics_library.json.
    """
    rank = {"L": 0, "M": 1, "H": 2}
    counts = {"H": 0, "M": 0, "L": 0}
    formula_tmpl = ap_msr_excel_formula("S", "F", "M", 5)
    seff_tmpl = effective_severity_excel_formula("H", "N", "R", 5)

    for s in range(1, 11):
        for f in range(1, 11):
            for m in range(1, 11):
                py_ap = calc_ap_msr(s, f, m)
                xl_ap = eval_excel_if_formula(formula_tmpl, {"S5": s, "F5": f, "M5": m})
                if py_ap != xl_ap:
                    raise AssertionError(f"Formula mismatch at ({s},{f},{m}): py={py_ap} vs xl={xl_ap}")
                counts[py_ap] += 1
                # Monotonicity checks
                if s < 10 and rank[calc_ap_msr(s + 1, f, m)] < rank[py_ap]:
                    raise AssertionError(f"Non-monotonic in S at ({s},{f},{m})")
                if f < 10 and rank[calc_ap_msr(s, f + 1, m)] < rank[py_ap]:
                    raise AssertionError(f"Non-monotonic in F at ({s},{f},{m})")
                if m < 10 and rank[calc_ap_msr(s, f, m + 1)] < rank[py_ap]:
                    raise AssertionError(f"Non-monotonic in M at ({s},{f},{m})")

    # Verify blank handling in Excel formulas
    if eval_excel_if_formula(formula_tmpl, {"S5": "", "F5": 5, "M5": 5}) != "":
        raise AssertionError("AP-MSR Excel formula failed blank-input guard")
    if eval_excel_if_formula(seff_tmpl, {"H5": 10, "N5": 7, "R5": 1}) != 7:
        raise AssertionError("S_eff Excel formula failed M=1 mitigation rule")
    if eval_excel_if_formula(seff_tmpl, {"H5": 10, "N5": 7, "R5": 2}) != 10:
        raise AssertionError("S_eff Excel formula failed M>1 unmitigated rule")
    if eval_excel_if_formula(seff_tmpl, {"H5": "", "N5": 7, "R5": 1}) != "":
        raise AssertionError("S_eff Excel formula failed blank-input guard")

    if counts != EXPECTED_MSR_AP_COUNTS:
        raise AssertionError(f"AP-MSR distribution mismatch: got {counts}, expected {EXPECTED_MSR_AP_COUNTS}")

    # Verify library JSON integrity
    lib_data = load_msr_library(lib_path)
    items = lib_data["msr_items"]
    init_dist = {"H": 0, "M": 0, "L": 0}
    opt_dist = {"H": 0, "M": 0, "L": 0}
    for it in items:
        si = effective_severity_msr(int(it["s_init"]), int(it["s_mit"]), int(it["m_init"]))
        init_dist[calc_ap_msr(si, int(it["f_init"]), int(it["m_init"]))] += 1
        so = effective_severity_msr(int(it["s_init"]), int(it["s_mit"]), int(it["opt_m"]))
        opt_dist[calc_ap_msr(so, int(it["opt_f"]), int(it["opt_m"]))] += 1

    return {
        "status": "PASS",
        "matrix_cells_verified": 1000,
        "excel_formula_equivalence": "1000/1000 PASS",
        "monotonicity_check": "PASS (S, F, M)",
        "m1_mitigated_severity_rule": "PASS",
        "ap_msr_distribution": counts,
        "library_path": str(lib_path),
        "library_msr_count": len(items),
        "library_initial_ap": init_dist,
        "library_optimized_ap": opt_dist,
    }


def build_msr_workbook(
    lib_path: Path,
    out_workspace: Path,
    out_archive: Optional[Path] = None,
    project_code: Optional[str] = None,
) -> Dict[str, Any]:
    """Generate a 2-sheet AIAG-VDA Supplemental FMEA-MSR Excel workbook with native formulas and view hygiene.

    :param lib_path: Path to fmea_msr_mechatronics_library.json.
    :param out_workspace: Target workspace output .xlsx file path.
    :param out_archive: Optional byte-identical archive copy path (copied via shutil.copy2).
    :param project_code: Optional project code override (defaults to library default_project.project_code).
    """
    lib_data = load_msr_library(lib_path)
    proj_meta = lib_data.get("default_project", {})
    proj = project_code or proj_meta.get("project_code", "DEMO-LLP-V1")
    doc_ver = proj_meta.get("document_version", "Ver1.00")
    items: List[Dict[str, Any]] = lib_data["msr_items"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "FMEA-MSR补充分析表"

    # Shared corporate styling palette (aligned with optomech-dfmea cascade workbooks)
    thin = Side(style="thin", color="BFBFBF")
    med = Side(style="medium", color="1F4E78")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    bdr_hdr = Border(left=thin, right=thin, top=med, bottom=med)

    font_title = Font(name="Microsoft YaHei", size=14, bold=True, color="FFFFFF")
    font_kpi = Font(name="Microsoft YaHei", size=10, bold=True, color="1F4E78")
    font_grp = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
    font_hdr = Font(name="Microsoft YaHei", size=9.5, bold=True, color="FFFFFF")
    font_base = Font(name="Microsoft YaHei", size=9, color="1F1F1F")
    font_bold = Font(name="Microsoft YaHei", size=9, bold=True, color="1F1F1F")
    font_H = Font(name="Microsoft YaHei", size=9.5, bold=True, color="9C0006")
    font_M = Font(name="Microsoft YaHei", size=9.5, bold=True, color="9C6500")
    font_L = Font(name="Microsoft YaHei", size=9.5, bold=True, color="006100")

    fill_title = PatternFill("solid", fgColor="1F4E78")
    fill_kpi = PatternFill("solid", fgColor="D9E1F2")
    fill_grp_struct = PatternFill("solid", fgColor="2F5597")
    fill_grp_fail = PatternFill("solid", fgColor="833C0C")
    fill_grp_risk = PatternFill("solid", fgColor="7F6000")
    fill_grp_opt = PatternFill("solid", fgColor="375623")
    fill_hdr = PatternFill("solid", fgColor="203764")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_zebra = PatternFill("solid", fgColor="F5F8FC")
    fill_H = PatternFill("solid", fgColor="FFC7CE")
    fill_M = PatternFill("solid", fgColor="FFEB9C")
    fill_L = PatternFill("solid", fgColor="C6EFCE")
    fill_sec_sub = PatternFill("solid", fgColor="E9EDF4")

    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)

    n_items = len(items)
    row_start = 5
    row_end = row_start + n_items - 1

    # =========================================================================
    # SHEET 1: FMEA-MSR补充分析表
    # =========================================================================
    ws.merge_cells("A1:AG1")
    ws["A1"] = f"{proj} — AIAG & VDA 第五版 光-机-热-电-软一体化补充 FMEA-MSR（监视及系统响应）分析表 ({doc_ver})"
    ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = font_title, fill_title, al_c
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:AG2")
    ws["A2"] = (
        f'="MSR总条目：" & COUNTA(A{row_start}:A{row_end}) & " 条 | 初始AP-MSR：H=" '
        f'& COUNTIF(T{row_start}:T{row_end},"H") & " / M=" & COUNTIF(T{row_start}:T{row_end},"M") '
        f'& " / L=" & COUNTIF(T{row_start}:T{row_end},"L") & " → 优化后AP-MSR：H=" '
        f'& COUNTIF(AF{row_start}:AF{row_end},"H") & " / M=" & COUNTIF(AF{row_start}:AF{row_end},"M") '
        f'& " / L=" & COUNTIF(AF{row_start}:AF{row_end},"L") & " | 安全法规项(S_init≥9)=" '
        f'& COUNTIF(H{row_start}:H{row_end},">=9") & " | 硬件容错缓解(M\'=1启用S_mit)=" '
        f'& COUNTIF(AD{row_start}:AD{row_end},1) & " 项"'
    )
    ws["A2"].font, ws["A2"].fill, ws["A2"].alignment = font_kpi, fill_kpi, al_l
    ws.row_dimensions[2].height = 24

    # Step Group Header Banner (Row 3)
    groups = [
        ("A3:F3", "步骤2-3：机电软结构边界与运行期功能安全目标", fill_grp_struct),
        ("G3:N3", "步骤4：失效链、FTTI 与目标安全状态（初始 S_init vs 缓解后 S_mit）", fill_grp_fail),
        ("O3:U3", "步骤5：现行控制与初始 MSR 风险评估（S_eff × F × M → AP-MSR）", fill_grp_risk),
        ("V3:AG3", "步骤6：机电软优化措施、跨专业复核与优化后残余风险闭环", fill_grp_opt),
    ]
    for rng, label, gfill in groups:
        ws.merge_cells(rng)
        tl = rng.split(":")[0]
        ws[tl] = label
        ws[tl].font, ws[tl].fill, ws[tl].alignment = font_grp, gfill, al_c
        col_a, col_b = rng.split(":")
        c1 = openpyxl.utils.column_index_from_string(re.sub(r"\d+", "", col_a))
        c2 = openpyxl.utils.column_index_from_string(re.sub(r"\d+", "", col_b))
        for ci in range(c1, c2 + 1):
            cell_g = ws.cell(3, ci)
            cell_g.fill = gfill
            cell_g.border = bdr
    ws.row_dimensions[3].height = 22

    headers = [
        "MSR编号", "关联DFMEA", "机电软子系统\n(上一级元素)", "聚焦硬件/软硬件\n接口元素",
        "下一级失效源 /\n信号链路特征", "运行期功能与\n安全目标要求",
        "初始失效影响 FE_init\n(无监视响应时)", "初始严重度\nS_init", "运行期失效模式\n(FM)",
        "失效起因\n(FC)", "故障容错时间间隔\n(FTTI)", "目标安全状态定义\n(Safe State)",
        "缓解后失效影响 FE_mit\n(进入安全状态后)", "缓解后严重度\nS_mit",
        "现行技术预防控制\n(PC)", "初始频度\nF", "现行运行期监视与\n系统响应", "初始监视度\nM",
        "初始有效严重度\nS_eff", "初始\nAP-MSR", "筛选/特殊\n特性标识",
        "优化技术预防措施\n(降低 F)", "优化监视与系统响应\n措施(降低 M / 保 FTTI)",
        "光机接口\n责任人", "电控/软件协同\n复核接口", "目标完成\n日期", "状态",
        "计划验证证据\n(HIL/故障注入报告)", "优化后\n频度 F'", "优化后\n监视度 M'",
        "优化后有效\n严重度 S_eff'", "优化后\nAP-MSR", "备注与规格书复核说明",
    ]
    col_widths = {
        "A": 9.5, "B": 13.0, "C": 20.0, "D": 22.0, "E": 22.0, "F": 26.0,
        "G": 28.0, "H": 8.5, "I": 22.0, "J": 26.0, "K": 20.0, "L": 26.0,
        "M": 26.0, "N": 8.5, "O": 22.0, "P": 7.5, "Q": 26.0, "R": 7.5,
        "S": 9.0, "T": 8.5, "U": 11.5, "V": 28.0, "W": 30.0, "X": 10.0,
        "Y": 24.0, "Z": 11.5, "AA": 7.5, "AB": 26.0, "AC": 8.0, "AD": 8.0,
        "AE": 9.5, "AF": 8.5, "AG": 26.0,
    }
    for col_let, w in col_widths.items():
        ws.column_dimensions[col_let].width = w
    for ci, htxt in enumerate(headers, 1):
        c = ws.cell(4, ci, htxt)
        c.font, c.fill, c.alignment, c.border = font_hdr, fill_hdr, al_c, bdr_hdr
    ws.row_dimensions[4].height = 32

    int_cols = {8, 14, 16, 18, 19, 29, 30, 31}
    center_cols = {1, 2, 8, 14, 16, 18, 19, 20, 21, 24, 26, 27, 29, 30, 31, 32}

    for idx, it in enumerate(items, 1):
        r = row_start + idx - 1
        s_init = int(it["s_init"])
        s_mit = int(it["s_mit"])
        f_init = int(it["f_init"])
        m_init = int(it["m_init"])
        opt_f = int(it["opt_f"])
        opt_m = int(it["opt_m"])

        s_eff_i = effective_severity_msr(s_init, s_mit, m_init)
        ap_i = calc_ap_msr(s_eff_i, f_init, m_init)
        s_eff_o = effective_severity_msr(s_init, s_mit, opt_m)
        ap_o = calc_ap_msr(s_eff_o, opt_f, opt_m)

        row_vals = [
            it["msr_id"],
            ", ".join(it["linked_dfmea_ids"]),
            it["subsystem"],
            it["focus_element"],
            it["child_element"],
            it["operating_function"],
            it["fe_init"],
            s_init,
            it["fm"],
            it["fc"],
            it["ftti"],
            it["safe_state"],
            it["fe_mit"],
            s_mit,
            it["curr_pc"],
            f_init,
            it["curr_monitoring"],
            m_init,
            effective_severity_excel_formula("H", "N", "R", r),
            ap_msr_excel_formula("S", "P", "R", r),
            it["filter_type"],
            it["opt_pc"],
            it["opt_monitoring"],
            it["owner_name"],
            it["ee_sw_review"],
            it["target_date"],
            it["status"],
            it["evidence"],
            opt_f,
            opt_m,
            effective_severity_excel_formula("H", "N", "AD", r),
            ap_msr_excel_formula("AE", "AC", "AD", r),
            it["remark"],
        ]

        base_fill = fill_zebra if idx % 2 == 0 else fill_white
        for ci, val in enumerate(row_vals, 1):
            c = ws.cell(r, ci, val)
            c.border = bdr
            c.alignment = al_c if ci in center_cols else al_l
            c.fill = base_fill
            c.font = font_bold if ci in (1, 2, 8, 14, 16, 18, 19, 21, 24, 29, 30, 31) else font_base
            if ci in int_cols:
                c.number_format = "0"
            elif ci in (20, 32):
                c.number_format = "General"
            else:
                c.number_format = "@" if ci in (1, 2, 26) else "General"
            if ci == 20:
                c.fill = fill_H if ap_i == "H" else (fill_M if ap_i == "M" else fill_L)
                c.font = font_H if ap_i == "H" else (font_M if ap_i == "M" else font_L)
            elif ci == 32:
                c.fill = fill_H if ap_o == "H" else (fill_M if ap_o == "M" else fill_L)
                c.font = font_H if ap_o == "H" else (font_M if ap_o == "M" else font_L)

        ws.row_dimensions[r].height = estimate_row_height(
            [
                (it["operating_function"], 26.0),
                (it["fe_init"], 28.0),
                (it["fc"], 26.0),
                (it["safe_state"], 26.0),
                (it["opt_pc"], 28.0),
                (it["opt_monitoring"], 30.0),
                (it["remark"], 26.0),
            ],
            min_h=54.0,
        )

    # Native H/M/L Conditional Formatting on Initial AP-MSR (T) and Optimized AP-MSR (AF)
    for ap_col in ("T", "AF"):
        rng = f"{ap_col}{row_start}:{ap_col}{row_end}"
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"H"'], fill=fill_H, font=font_H))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"M"'], fill=fill_M, font=font_M))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"L"'], fill=fill_L, font=font_L))
    ws.freeze_panes = "D5"

    # =========================================================================
    # SHEET 2: MSR风险看板与安全状态定义
    # =========================================================================
    ws2 = wb.create_sheet(title="MSR风险看板与安全状态定义")
    s1_ref = "'FMEA-MSR补充分析表'"
    ws2.merge_cells("A1:I1")
    ws2["A1"] = f"{proj} — FMEA-MSR 风险统计看板、FTTI 安全状态架构与 Table C3.4 规则说明 ({doc_ver})"
    ws2["A1"].font, ws2["A1"].fill, ws2["A1"].alignment = font_title, fill_title, al_c
    ws2.row_dimensions[1].height = 30

    ws2_widths = {"A": 12.0, "B": 26.0, "C": 14.0, "D": 14.0, "E": 20.0, "F": 30.0, "G": 28.0, "H": 12.0, "I": 28.0}
    for col_let, w in ws2_widths.items():
        ws2.column_dimensions[col_let].width = w

    # --- Section A: COUNTIF Risk KPI Dashboard ---
    ws2.merge_cells("A3:I3")
    ws2["A3"] = "一、FMEA-MSR 动态风险闭环统计看板（原生 COUNTIF / COUNTA 实时联动页签1）"
    ws2["A3"].font, ws2["A3"].fill, ws2["A3"].alignment = font_grp, fill_grp_struct, al_l
    ws2.row_dimensions[3].height = 24

    kpi_hdrs = ["统计维度", "指标项说明", "初始状态", "优化后状态", "达标 / 闭环判据", "跨职能接口统计", "统计项", "条目数", "协同说明"]
    for ci, h in enumerate(kpi_hdrs, 1):
        c = ws2.cell(4, ci, h)
        c.font, c.fill, c.alignment, c.border = font_hdr, fill_hdr, al_c, bdr_hdr
    ws2.row_dimensions[4].height = 24

    kpi_rows = [
        (
            "总条目数", "机电软一体化 MSR 失效链总数",
            f"=COUNTA({s1_ref}!A{row_start}:A{row_end})", f"=COUNTA({s1_ref}!A{row_start}:A{row_end})",
            "≥ 8 条光-机-热-电-软全覆盖",
            "光机接口责任", "光学接口（张工）", f'=COUNTIF({s1_ref}!X{row_start}:X{row_end},"张工")', "APC功率/触发同步/窗口SNR",
        ),
        (
            "AP-MSR = H", "高优先级（必须改进或严格论证）",
            f'=COUNTIF({s1_ref}!T{row_start}:T{row_end},"H")', f'=COUNTIF({s1_ref}!AF{row_start}:AF{row_end},"H")',
            "优化后清零（目标 = 0）",
            "光机接口责任", "结构接口（李工）", f'=COUNTIF({s1_ref}!X{row_start}:X{row_end},"李工")', "温控NTC/硬件急停/露点密封",
        ),
        (
            "AP-MSR = M", "中优先级（应制定监视/防错措施）",
            f'=COUNTIF({s1_ref}!T{row_start}:T{row_end},"M")', f'=COUNTIF({s1_ref}!AF{row_start}:AF{row_end},"M")',
            "优化后清零（目标 = 0）",
            "光机接口责任", "工艺接口（王工）", f'=COUNTIF({s1_ref}!X{row_start}:X{row_end},"王工")', "24V浪涌ESD/Flash标定CRC",
        ),
        (
            "AP-MSR = L", "低优先级（风险受控可接受）",
            f'=COUNTIF({s1_ref}!T{row_start}:T{row_end},"L")', f'=COUNTIF({s1_ref}!AF{row_start}:AF{row_end},"L")',
            "100% 收敛至 L",
            "电控/软件协同", "需电控/软件负责人复核", f'=COUNTIF({s1_ref}!Y{row_start}:Y{row_end},"*需电控/软件负责人复核*")', "全部机电软边界须联合会签",
        ),
        (
            "安全法规项", "初始危害 S_init ≥ 9（激光安全/急停）",
            f'=COUNTIF({s1_ref}!H{row_start}:H{row_end},">=9")', f'=COUNTIF({s1_ref}!AE{row_start}:AE{row_end},">=9")',
            "经M'=1硬切断缓解S_eff降至≤7",
            "特殊特性统计", "安全法规项 [S]", f'=COUNTIF({s1_ref}!U{row_start}:U{row_end},"*[S]*")', "强制硬件独立互锁与认证",
        ),
        (
            "硬件容错缓解", "满足 AIAG-VDA M=1 启用 S_mit 条目",
            f"=COUNTIF({s1_ref}!R{row_start}:R{row_end},1)", f"=COUNTIF({s1_ref}!AD{row_start}:AD{row_end},1)",
            "仅限独立硬件双通道/比较器",
            "特殊特性统计", "关键特性 [CC] / 隐患 [QH]", f'=COUNTIF({s1_ref}!U{row_start}:U{row_end},"*[QH]*")', "全数纳入HIL故障注入验证",
        ),
    ]
    for ri, krow in enumerate(kpi_rows, 5):
        zfill = fill_zebra if ri % 2 == 0 else fill_white
        for ci, val in enumerate(krow, 1):
            c = ws2.cell(ri, ci, val)
            c.border = bdr
            c.fill = zfill
            c.font = font_bold if ci in (1, 3, 4, 6, 8) else font_base
            c.alignment = al_c if ci in (1, 3, 4, 6, 8) else al_l
            if ci in (3, 4, 8):
                c.number_format = "0"
        if ri == 6:
            ws2.cell(ri, 3).fill, ws2.cell(ri, 3).font = fill_H, font_H
            ws2.cell(ri, 4).fill, ws2.cell(ri, 4).font = fill_L, font_L
        elif ri == 7:
            ws2.cell(ri, 3).fill, ws2.cell(ri, 3).font = fill_M, font_M
            ws2.cell(ri, 4).fill, ws2.cell(ri, 4).font = fill_L, font_L
        elif ri == 8:
            ws2.cell(ri, 4).fill, ws2.cell(ri, 4).font = fill_L, font_L
        ws2.row_dimensions[ri].height = 24

    # --- Section B: Safe State & FTTI Architecture Summary Table ---
    sec_b_row = 12
    ws2.merge_cells(f"A{sec_b_row}:I{sec_b_row}")
    ws2[f"A{sec_b_row}"] = "二、安全状态（Safe State）与故障容错时间间隔（FTTI）架构总表（动态链接页签1）"
    ws2[f"A{sec_b_row}"].font, ws2[f"A{sec_b_row}"].fill, ws2[f"A{sec_b_row}"].alignment = font_grp, fill_grp_fail, al_l
    ws2.row_dimensions[sec_b_row].height = 24

    ss_hdrs = [
        "MSR编号", "聚焦硬件/软硬件接口元素", "初始严重度 S_init", "缓解严重度 S_mit",
        "故障容错时间间隔 (FTTI)", "目标安全状态定义 (Safe State)",
        "优化监视与响应层级", "光机责任人", "电控/软件协同复核",
    ]
    for ci, h in enumerate(ss_hdrs, 1):
        c = ws2.cell(sec_b_row + 1, ci, h)
        c.font, c.fill, c.alignment, c.border = font_hdr, fill_hdr, al_c, bdr_hdr
    ws2.row_dimensions[sec_b_row + 1].height = 26

    for idx, it in enumerate(items, 1):
        sr1 = row_start + idx - 1
        sr2 = sec_b_row + 1 + idx
        vals = [
            f"={s1_ref}!A{sr1}",
            f"={s1_ref}!D{sr1}",
            f"={s1_ref}!H{sr1}",
            f"={s1_ref}!N{sr1}",
            f"={s1_ref}!K{sr1}",
            f"={s1_ref}!L{sr1}",
            f"={s1_ref}!W{sr1}",
            f"={s1_ref}!X{sr1}",
            f"={s1_ref}!Y{sr1}",
        ]
        zfill = fill_zebra if idx % 2 == 0 else fill_white
        for ci, val in enumerate(vals, 1):
            c = ws2.cell(sr2, ci, val)
            c.border = bdr
            c.fill = zfill
            c.font = font_bold if ci in (1, 3, 4, 8) else font_base
            c.alignment = al_c if ci in (1, 3, 4, 8) else al_l
            if ci in (3, 4):
                c.number_format = "0"
        ws2.row_dimensions[sr2].height = estimate_row_height(
            [(it["safe_state"], 30.0), (it["opt_monitoring"], 28.0), (it["ee_sw_review"], 28.0)],
            min_h=40.0,
        )

    # --- Section C: AIAG-VDA Table C3.4 AP-MSR Matrix Reference ---
    sec_c_row = sec_b_row + 2 + n_items + 1
    ws2.merge_cells(f"A{sec_c_row}:I{sec_c_row}")
    ws2[f"A{sec_c_row}"] = "三、AIAG & VDA 补充 FMEA-MSR 措施优先级矩阵（Table C3.4，1000组合：H=180 / M=228 / L=592）与 M=1 缓解规则"
    ws2[f"A{sec_c_row}"].font, ws2[f"A{sec_c_row}"].fill, ws2[f"A{sec_c_row}"].alignment = font_grp, fill_grp_opt, al_l
    ws2.row_dimensions[sec_c_row].height = 24

    rule_hdrs = ["有效严重度 S_eff", "运行期频度 F", "监视度 M = 7–10", "监视度 M = 6", "监视度 M = 1–5", "核心判定与工程含义说明"]
    ws2.merge_cells(f"F{sec_c_row + 1}:I{sec_c_row + 1}")
    for ci, h in enumerate(rule_hdrs[:5], 1):
        c = ws2.cell(sec_c_row + 1, ci, h)
        c.font, c.fill, c.alignment, c.border = font_hdr, fill_hdr, al_c, bdr_hdr
    ws2.cell(sec_c_row + 1, 6, rule_hdrs[5]).font = font_hdr
    ws2.cell(sec_c_row + 1, 6).alignment = al_c
    for ci in range(6, 10):
        ws2.cell(sec_c_row + 1, ci).fill = fill_hdr
        ws2.cell(sec_c_row + 1, ci).border = bdr_hdr
    ws2.row_dimensions[sec_c_row + 1].height = 24

    matrix_summary = [
        ("9–10（安全/法规）", "7–10（高-极高）", "H", "H", "H", "安全法规项在高频下无论监视如何均为 H，必须先设计降频 F"),
        ("9–10（安全/法规）", "5–6（中等）", "H", "H", "M", "中等频度须同步强化独立硬件监视（M≤5 降至 M；若 M=1 则改用 S_mit）"),
        ("9–10（安全/法规）", "2–4（低-极低）", "M", "L", "L", "低频安全项配合可靠监视（M≤6）收敛为 L；M≥7 仍需改善"),
        ("7–8（主功能丧失）", "7–10（高-极高）", "H", "M", "M", "高频主功能失效须有 M≤6 诊断覆盖方可降为 M，并同步降低频度 F"),
        ("7–8（主功能丧失）", "2–6（低-中等）", "M", "L", "L", "具备有效运行期监视（M≤6）即可收敛至 L；无监视（M≥7）维持 M"),
        ("4–6（次功能降级）", "7–10 / 5–6 / 2–4", "H / M / L", "M / L / L", "M / L / L", "次功能仅在高频(F≥7)或中频缺监视(F=5-6, M≥7)时触发 H/M"),
        ("1–3 或 F=1", "1–10（任意）", "L", "L", "L", "轻微影响或物理防错不可能发生（F=1）全部为 L"),
        ("M = 1 特殊规则", "AIAG-VDA 4.5.3", "—", "—", "S_eff = S_mit", "仅当 M=1（独立硬件/容错监视且实测在 FTTI 内进入安全状态）时启用 S_mit；否则严格采用 S_init"),
    ]
    for offset, mrow in enumerate(matrix_summary, 2):
        rr = sec_c_row + offset
        ws2.merge_cells(f"F{rr}:I{rr}")
        zfill = fill_sec_sub if offset == len(matrix_summary) + 1 else (fill_zebra if offset % 2 == 0 else fill_white)
        for ci in range(1, 6):
            c = ws2.cell(rr, ci, mrow[ci - 1])
            c.border = bdr
            c.alignment = al_c
            v = mrow[ci - 1]
            if v == "H":
                c.fill, c.font = fill_H, font_H
            elif v == "M":
                c.fill, c.font = fill_M, font_M
            elif v == "L":
                c.fill, c.font = fill_L, font_L
            else:
                c.fill = zfill
                c.font = font_bold if ci in (1, 5) else font_base
        ws2.cell(rr, 6, mrow[5]).font = font_bold if offset == len(matrix_summary) + 1 else font_base
        ws2.cell(rr, 6).alignment = al_l
        for ci in range(6, 10):
            ws2.cell(rr, ci).fill = zfill
            ws2.cell(rr, ci).border = bdr
        ws2.row_dimensions[rr].height = 24

    ws2.freeze_panes = "A5"

    # =========================================================================
    # Enforce openpyxl View Hygiene (no [Group] tabSelected hazard, topLeftCell="A1")
    # =========================================================================
    wb.active = 0
    for si, sheet_obj in enumerate(wb.worksheets):
        sv = sheet_obj.views.sheetView[0]
        sv.tabSelected = (si == 0)
        sv.topLeftCell = "A1"
        sv.showGridLines = True
        sheet_obj.page_setup.orientation = sheet_obj.ORIENTATION_LANDSCAPE

    out_workspace.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_workspace)
    ws_sha = hashlib.sha256(out_workspace.read_bytes()).hexdigest()

    if out_archive:
        out_archive.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(out_workspace, out_archive)
        arc_sha = hashlib.sha256(out_archive.read_bytes()).hexdigest()
        if ws_sha != arc_sha:
            raise RuntimeError(f"Archive SHA-256 mismatch: {ws_sha} != {arc_sha}")

    # Closed-loop post-save verification on persisted .xlsx
    verify_res = verify_msr_workbook(out_workspace)
    return {
        "status": "PASS",
        "project": proj,
        "output_workspace": str(out_workspace),
        "output_archive": str(out_archive) if out_archive else "",
        "size_bytes": out_workspace.stat().st_size,
        "sha256": ws_sha,
        **verify_res,
    }


def verify_msr_workbook(xlsx_path: Path) -> Dict[str, Any]:
    """Verify saved FMEA-MSR Excel workbook for view hygiene, formula integrity, and COUNTIF syntax.

    :param xlsx_path: Path to generated FMEA-MSR .xlsx workbook.
    """
    if not xlsx_path.is_file():
        raise FileNotFoundError(f"Workbook not found: {xlsx_path}")

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for zname in zf.namelist():
            if zname.startswith("xl/worksheets/sheet") and zname.endswith(".xml"):
                xml_txt = zf.read(zname).decode("utf-8", errors="ignore")
                if r"*\[S\]*" in xml_txt or r"*\[QH\]*" in xml_txt:
                    raise AssertionError(f"{zname}: contains escaped bracket wildcard in COUNTIF")

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    expected_sheets = ["FMEA-MSR补充分析表", "MSR风险看板与安全状态定义"]
    if wb.sheetnames != expected_sheets:
        raise AssertionError(f"Unexpected sheetnames: {wb.sheetnames} != {expected_sheets}")

    tab_sel = [bool(s.views.sheetView[0].tabSelected) for s in wb.worksheets]
    if tab_sel != [True, False]:
        raise AssertionError(f"View hygiene failed: tabSelected={tab_sel} (must be [True, False])")
    top_lefts = [s.views.sheetView[0].topLeftCell for s in wb.worksheets]
    if top_lefts != ["A1", "A1"]:
        raise AssertionError(f"View hygiene failed: topLeftCell={top_lefts} (must be ['A1', 'A1'])")

    ws1 = wb["FMEA-MSR补充分析表"]
    row_count = 0
    init_ap_dist = {"H": 0, "M": 0, "L": 0}
    opt_ap_dist = {"H": 0, "M": 0, "L": 0}
    for r in range(5, ws1.max_row + 1):
        mid = ws1.cell(r, 1).value
        if not mid:
            continue
        row_count += 1
        s_init = int(ws1.cell(r, 8).value)
        s_mit = int(ws1.cell(r, 14).value)
        f_init = int(ws1.cell(r, 16).value)
        m_init = int(ws1.cell(r, 18).value)
        opt_f = int(ws1.cell(r, 29).value)
        opt_m = int(ws1.cell(r, 30).value)

        seff_i_f = str(ws1.cell(r, 19).value)
        ap_i_f = str(ws1.cell(r, 20).value)
        seff_o_f = str(ws1.cell(r, 31).value)
        ap_o_f = str(ws1.cell(r, 32).value)
        if not (seff_i_f.startswith("=IF(") and ap_i_f.startswith("=IF(") and seff_o_f.startswith("=IF(") and ap_o_f.startswith("=IF(")):
            raise AssertionError(f"Row {r} ({mid}): missing native Excel formulas in S_eff/AP-MSR columns")

        s_eff_i = eval_excel_if_formula(seff_i_f, {f"H{r}": s_init, f"N{r}": s_mit, f"R{r}": m_init})
        ap_i = eval_excel_if_formula(ap_i_f, {f"S{r}": s_eff_i, f"P{r}": f_init, f"R{r}": m_init})
        s_eff_o = eval_excel_if_formula(seff_o_f, {f"H{r}": s_init, f"N{r}": s_mit, f"AD{r}": opt_m})
        ap_o = eval_excel_if_formula(ap_o_f, {f"AE{r}": s_eff_o, f"AC{r}": opt_f, f"AD{r}": opt_m})
        if ap_i != calc_ap_msr(s_eff_i, f_init, m_init) or ap_o != calc_ap_msr(s_eff_o, opt_f, opt_m):
            raise AssertionError(f"Row {r} ({mid}): Excel AP formula mismatches calc_ap_msr")
        if ap_o == "H":
            raise AssertionError(f"Row {r} ({mid}): post-optimization AP-MSR remains H")
        init_ap_dist[ap_i] += 1
        opt_ap_dist[ap_o] += 1

    if row_count < 8:
        raise AssertionError(f"Expected >= 8 MSR rows in workbook, got {row_count}")

    return {
        "sheets": wb.sheetnames,
        "tab_selected": tab_sel,
        "top_left_cells": top_lefts,
        "msr_row_count": row_count,
        "initial_ap_msr": init_ap_dist,
        "optimized_ap_msr": opt_ap_dist,
        "formula_audit": "PASS (all S_eff & AP-MSR native formulas verified)",
    }


def main(argv: Optional[List[str]] = None) -> int:
    """CLI entrypoint for Supplemental FMEA-MSR self-test and Excel workbook generation.

    :param argv: Optional CLI argument list (defaults to sys.argv[1:]).
    """
    parser = argparse.ArgumentParser(
        description="AIAG & VDA 5th-Ed Supplemental FMEA-MSR Library Validator & Excel Generator"
    )
    parser.add_argument(
        "--library",
        default=str(DEFAULT_LIB_PATH),
        help="Path to fmea_msr_mechatronics_library.json",
    )
    parser.add_argument(
        "--self-test",
        action="store_true",
        help="Run 1000-cell Table C3.4 AP-MSR matrix, Excel formula equivalence, and library checks",
    )
    parser.add_argument("--out", help="Output FMEA-MSR Excel workbook (.xlsx) path")
    parser.add_argument("--archive", help="Optional byte-identical archive copy path (.xlsx)")
    parser.add_argument("--project", help="Optional project code override (default: DEMO-LLP-V1)")
    args = parser.parse_args(argv)

    lib_path = Path(args.library)
    results: Dict[str, Any] = {}
    if args.self_test:
        results["self_test"] = run_self_test(lib_path)
    if args.out:
        lib_dir_str = str(Path(__file__).resolve().parent)
        if lib_dir_str not in sys.path:
            sys.path.insert(0, lib_dir_str)
        import validate_dfmea_5th as val5

        val5.ensure_distinct_paths(Path(args.out), [lib_path], label="--out")
        if args.archive:
            val5.ensure_distinct_paths(Path(args.archive), [lib_path, Path(args.out)], label="--archive")
        results["build"] = build_msr_workbook(
            lib_path,
            Path(args.out),
            Path(args.archive) if args.archive else None,
            project_code=args.project,
        )
    if not args.self_test and not args.out:
        parser.error("Specify at least one of --self-test or --out <path.xlsx>")

    print(json.dumps(results, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
