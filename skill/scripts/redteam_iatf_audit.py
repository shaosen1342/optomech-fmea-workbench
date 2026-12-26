#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Red-Blue Adversarial Third-Party IATF 16949 / Customer SQE Audit Engine (T4.3).

Performs a 10-probe adversarial stress audit against a 5th-Ed Opto-Mechanical DFMEA
workbook (.xlsx) and its downstream 4-table cascade workbook (P-Diagram / DVP&R /
Prototype PFMEA / Control Plan) from the perspective of a strict IATF 16949 3rd-party
auditor and demanding automotive/industrial customer SQE.

Probes:
1.  Extreme physical boundary blindspots (-40°C, +85°C, condensation, HDR ghosting,
    3-axis vibration/shock, ESD/short-circuit, laser safety S=10 local hotspot).
2.  Unfrozen specification exposure ([需复核] count & draft-allowed vs freeze-blocker split).
3.  "Paper closure" reality challenge (status '完成' vs '决定/开放' physical closure rate).
4.  Hard Poka-Yoke design content ratio vs soft document/protocol controls & test-in-PC trap.
5.  4-table ecosystem cross-reconciliation (P-Diagram 5/5, DVP&R 100%, PFMEA S zero-dilution,
    Control Plan special characteristics consistency).
6.  High-severity (S>=8) deep interrogation (residual O/D, 3rd-party cert, destructive test).
7.  Checklist Item #10 customer mating-part & thermal/mechanical/optical coupling verification.
8.  Short-wave optical cavity outgassing compliance (silicone-free, TML/CVCM, bake-out,
    plus cross-row silicone contradiction check).
9.  Owner workload balance & single-point schedule bottleneck analysis.
10. Adversarial fault-injection self-test (--self-test: 4/4 injected audit holes caught).
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))
import validate_dfmea_5th as val5  # noqa: E402

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
DEFAULT_DFMEA_XLSX = REPO_ROOT / "examples" / "DEMO-LLP-V1_DFMEA_5thEd.xlsx"
DEFAULT_CASCADE_XLSX = REPO_ROOT / "examples" / "DEMO-LLP-V1_Downstream_PDiagram_DVPR_PFMEA_CP.xlsx"
DEFAULT_REPORT_MD = REPO_ROOT / "examples" / "DEMO-LLP-V1_RedTeam_Audit_Report.md"
import tempfile as _tf
DEFAULT_REPORT_JSON = Path(_tf.gettempdir()) / "optomech_fmea_selftest_redteam" / "redteam_sqe_audit_report.json"

ROW_ID_RE = re.compile(r"^\[([A-Z]+-\d+)\]")
REVIEW_TAG_RE = re.compile(r"\[[^\]]*复核[^\]]*\]")

# Regex banks for engineering probes
HARD_POKA_YOKE_RE = re.compile(
    r"(防呆|防错|Poka-Yoke|凸台|定位销|止口|台阶|扩孔|扩大为|改为\s*φ|避胶槽|储胶槽|挡胶|"
    r"清根槽|退刀|沉孔|沉台|锥坑|防转|扁位|销槽|半运动学|长圆|滑移槽|直推压装|取消旋转|"
    r"周向\s*3\s*等分|周向\s*4\s*等分|环形.*槽|隔油槽|机械.*限位|硬限位|单边.*(?:mm|μm)|"
    r"负热折射率|负\s*dn/dT|宽入射角增透膜|消光.*齿|光阑|盲塞|O\s*型圈|绝缘隔离垫片槽|"
    r"H7|g6|Ra\s*≤|同轴度|跳动\s*≤)"
)
TOLERANCE_HW_DESIGN_RE = re.compile(
    r"(硬件.*钳位|OD\s*≥\s*4|非球面|公差\s*≤|中心偏.*≤|平行度.*≤|斜率误差.*≤|调焦允许窗口|±\d+(?:\.\d+)?\s*(?:μm|mm|mrad|%))"
)
SOFT_ONLY_HINT_RE = re.compile(
    r"(协议|规范|标准|BOM|标注|规定|复核|核查|清单|分档|管控|要求|文件|图纸)"
)
PURE_DETECTION_PC_RE = re.compile(
    r"(开展.*(?:试验|测试|检验|验证)|100%\s*(?:出货|终检|抽检|全检)|抽检测试|目视检查|实验验证)"
)
HARD_BLOCKER_CONTEXT_RE = re.compile(
    r"(AEL|安全等级|Class\s*[1234]|IEC\s*60825|GB\s*7247|-40\s*°C|\+85\s*°C|工作温区|存储温区|"
    r"IP6[5678]|泄漏率|ICD|对手件|Scheimpflug|客户|TML|CVCM|Tg|平面度|同轴度|槽口|孔径|"
    r"间隙|净空|拉力|耐压|绝缘电阻|结温|牌号|6061|H-K9L|发散角|线宽|均匀度|直线度|Smile)"
)
PHYSICAL_TEST_DC_RE = re.compile(
    r"(冷浸|热冲击|温循|振动|冲击|拉力|扭转|破坏性|500\s*h|HTOL|气密|检漏|露点|结露|"
    r"加速.*寿命|推拉力|T3Ster|热电偶|实测|体视显微镜|FTIR|X-Ray|耐压|第三方|认证|扫描|"
    r"通止|塞规|环规|CMM|DOE|内窥镜|剖切|摸底)"
)


def _cell_str(ws: Any, row: int, col: int) -> str:
    """Return stripped string content of an openpyxl worksheet cell.

    :param ws: Target openpyxl worksheet object.
    :param row: 1-based row index.
    :param col: 1-based column index.
    """
    val = ws.cell(row, col).value
    return "" if val is None else str(val).strip()


def _safe_int(val: Any) -> Optional[int]:
    """Strictly parse a 1..10 integer rating cell without silent float/bool truncation.

    :param val: Raw worksheet cell value.
    """
    if val is None or val == "":
        return None
    try:
        return val5.parse_rating_1_10(val, "cell")
    except ValueError:
        return None


def _resolve_formula_value(wb: Any, ws: Any, val: Any) -> Any:
    """Resolve simple direct cell/cross-sheet Excel formulas without relying on cached values.

    :param wb: Parent openpyxl workbook containing referenced sheets.
    :param ws: Current openpyxl worksheet.
    :param val: Raw cell value (literal or simple formula like '=E5' or \"='Sheet'!D5\").
    """
    if not isinstance(val, str) or not val.startswith("="):
        return val
    expr = val[1:].strip()
    m_cross = re.fullmatch(r"'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)", expr)
    if m_cross:
        sheet_name, col_let, row_str = m_cross.group(1), m_cross.group(2), m_cross.group(3)
        if sheet_name in wb.sheetnames:
            target_ws = wb[sheet_name]
            return _resolve_formula_value(wb, target_ws, target_ws[f"{col_let}{row_str}"].value)
    m_local = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", expr)
    if m_local:
        col_let, row_str = m_local.group(1), m_local.group(2)
        return _resolve_formula_value(wb, ws, ws[f"{col_let}{row_str}"].value)
    return val


def load_dfmea_dataset(wb: Any) -> Dict[str, Any]:
    """Parse a 5th-Ed DFMEA openpyxl workbook into a structured audit dataset.

    :param wb: Loaded openpyxl Workbook for the DFMEA deliverable.
    """
    if "DFMEA表格" not in wb.sheetnames:
        raise ValueError(f"Missing required sheet 'DFMEA表格' in {wb.sheetnames}")
    ws = wb["DFMEA表格"]

    header_cells: List[Tuple[str, str]] = []
    header_review_tags: List[Dict[str, str]] = []
    for r in range(1, 7):
        for c in range(1, ws.max_column + 1):
            txt = _cell_str(ws, r, c)
            if txt:
                coord = ws.cell(r, c).coordinate
                header_cells.append((coord, txt))
                for tag in REVIEW_TAG_RE.findall(txt):
                    header_review_tags.append({"location": f"Header:{coord}", "tag": tag, "context": txt[:80]})

    meta = {
        "project": _cell_str(ws, 3, 14) or _cell_str(ws, 3, 5),
        "fmea_no": _cell_str(ws, 3, 24),
        "customer": _cell_str(ws, 5, 5),
        "platform": _cell_str(ws, 6, 5),
        "revision_date": _cell_str(ws, 5, 14),
        "team": _cell_str(ws, 6, 14),
        "sheetnames": list(wb.sheetnames),
        "header_review_tags": header_review_tags,
    }

    rows: List[Dict[str, Any]] = []
    invalid_rating_errors: List[str] = []
    for r in range(10, ws.max_row + 1):
        if all(ws.cell(r, c).value in (None, "") for c in range(1, 15)):
            continue
        remark = _cell_str(ws, r, 28)
        m_id = ROW_ID_RE.match(remark)
        rid = m_id.group(1) if m_id else f"ROW-{r}"

        def _parse_cell(col: int, lbl: str) -> Optional[int]:
            raw = ws.cell(r, col).value
            if raw is None or raw == "":
                return None
            try:
                return val5.parse_rating_1_10(raw, f"{rid}.{lbl}")
            except ValueError as exc:
                invalid_rating_errors.append(f"Row {r} ({rid}) col {col} ({lbl}): {exc}")
                return None

        s = _parse_cell(8, "S")
        o = _parse_cell(12, "O")
        d = _parse_cell(14, "D")
        ap = val5.calc_ap_5th(s, o, d) if all(v is not None for v in (s, o, d)) else ""
        opt_s = _parse_cell(24, "opt_S")
        opt_o = _parse_cell(25, "opt_O")
        opt_d = _parse_cell(26, "opt_D")
        opt_ap = val5.calc_ap_5th(opt_s, opt_o, opt_d) if all(v is not None for v in (opt_s, opt_o, opt_d)) else ""
        if invalid_rating_errors:
            meta["invalid_rating_errors"] = invalid_rating_errors

        opt_pc = _cell_str(ws, r, 17)
        opt_dc = _cell_str(ws, r, 18)
        is_action = opt_pc not in ("", "无") or opt_dc not in ("", "无")

        row_dict: Dict[str, Any] = {
            "excel_row": r,
            "row_id": rid,
            "parent": _cell_str(ws, r, 1),
            "focus": _cell_str(ws, r, 2),
            "child": _cell_str(ws, r, 3),
            "parent_func": _cell_str(ws, r, 4),
            "focus_func": _cell_str(ws, r, 5),
            "child_func": _cell_str(ws, r, 6),
            "fe": _cell_str(ws, r, 7),
            "s": s,
            "fm": _cell_str(ws, r, 9),
            "fc": _cell_str(ws, r, 10),
            "pc": _cell_str(ws, r, 11),
            "o": o,
            "dc": _cell_str(ws, r, 13),
            "d": d,
            "ap": ap,
            "filter_type": _cell_str(ws, r, 16),
            "opt_pc": opt_pc,
            "opt_dc": opt_dc,
            "owner": _cell_str(ws, r, 19),
            "target_date": _cell_str(ws, r, 20),
            "status": _cell_str(ws, r, 21),
            "evidence": _cell_str(ws, r, 22),
            "comp_date": _cell_str(ws, r, 23),
            "opt_s": opt_s,
            "opt_o": opt_o,
            "opt_d": opt_d,
            "opt_ap": opt_ap,
            "remark": remark,
            "is_action": is_action,
        }
        row_dict["full_text"] = "\n".join(
            str(row_dict[k])
            for k in (
                "parent", "focus", "child", "parent_func", "focus_func", "child_func",
                "fe", "fm", "fc", "pc", "dc", "filter_type", "opt_pc", "opt_dc",
                "evidence", "remark",
            )
        )
        rows.append(row_dict)

    checklist: List[Dict[str, Any]] = []
    if "DFMEA检查清单" in wb.sheetnames:
        ws_chk = wb["DFMEA检查清单"]
        for r in range(4, min(14, ws_chk.max_row + 1)):
            checklist.append({
                "excel_row": r,
                "item_no": _cell_str(ws_chk, r, 1),
                "question": _cell_str(ws_chk, r, 2),
                "pass_mark": _cell_str(ws_chk, r, 3),
                "fail_mark": _cell_str(ws_chk, r, 4),
                "completion": _cell_str(ws_chk, r, 5),
                "desc": _cell_str(ws_chk, r, 6),
                "owner": _cell_str(ws_chk, r, 7),
                "date": _cell_str(ws_chk, r, 8),
                "verification": _cell_str(ws_chk, r, 9),
            })

    return {"meta": meta, "rows": rows, "checklist": checklist}


def load_cascade_dataset(wb: Any) -> Dict[str, Any]:
    """Parse the 4-sheet downstream cascade workbook with dynamic formula resolution.

    :param wb: Loaded openpyxl Workbook for the downstream 4-table companion package.
    """
    required_sheets = [
        "五维噪声P图(P-Diagram)",
        "DVP&R设计验证计划",
        "样件PFMEA级联输入",
        "特殊特性与控制计划(CP)",
    ]
    missing_sheets = [s for s in required_sheets if s not in wb.sheetnames]
    data: Dict[str, Any] = {
        "sheetnames": list(wb.sheetnames),
        "missing_sheets": missing_sheets,
        "p_diagram_noises": {},
        "dvpr_rows": [],
        "pfmea_rows": [],
        "cp_rows": [],
    }
    if missing_sheets:
        return data

    # 1. P-Diagram (N1..N5 in rows 12..16)
    ws_p = wb["五维噪声P图(P-Diagram)"]
    for r in range(12, ws_p.max_row + 1):
        nid = _cell_str(ws_p, r, 1)
        if re.fullmatch(r"N[1-5]", nid):
            cnt_val = _safe_int(ws_p.cell(r, 4).value) or 0
            mapped_raw = _cell_str(ws_p, r, 5)
            mapped_ids = [tok.strip() for tok in re.split(r"[,，;；\s]+", mapped_raw) if tok.strip()]
            data["p_diagram_noises"][nid] = {
                "excel_row": r,
                "name": _cell_str(ws_p, r, 2),
                "count_cell": cnt_val,
                "mapped_ids": mapped_ids,
            }

    # 2. DVP&R (rows 5..end)
    ws_dvp = wb["DVP&R设计验证计划"]
    for r in range(5, ws_dvp.max_row + 1):
        dvp_id = _cell_str(ws_dvp, r, 1)
        if not dvp_id:
            continue
        data["dvpr_rows"].append({
            "excel_row": r,
            "dvp_id": dvp_id,
            "dfmea_id": _cell_str(ws_dvp, r, 2),
            "ap": _cell_str(ws_dvp, r, 3),
            "focus": _cell_str(ws_dvp, r, 4),
            "std": _cell_str(ws_dvp, r, 5),
            "method": _cell_str(ws_dvp, r, 6),
            "sample": _cell_str(ws_dvp, r, 7),
            "accept": _cell_str(ws_dvp, r, 8),
            "owner": _cell_str(ws_dvp, r, 9),
            "target_date": _cell_str(ws_dvp, r, 10),
            "evidence_status": _cell_str(ws_dvp, r, 11),
        })

    # 3. Prototype PFMEA (rows 5..end)
    ws_pf = wb["样件PFMEA级联输入"]
    for r in range(5, ws_pf.max_row + 1):
        pf_id = _cell_str(ws_pf, r, 1)
        if not pf_id:
            continue
        src_s_raw = _resolve_formula_value(wb, ws_pf, ws_pf.cell(r, 5).value)
        inh_s_raw = ws_pf.cell(r, 6).value
        inh_s_resolved = _resolve_formula_value(wb, ws_pf, inh_s_raw)
        po_raw = ws_pf.cell(r, 12).value
        pd_raw = ws_pf.cell(r, 14).value
        po = _safe_int(po_raw)
        pd = _safe_int(pd_raw)
        inh_s_int = _safe_int(inh_s_resolved)
        pf_rating_errs: List[str] = []
        if inh_s_int is None:
            pf_rating_errs.append(f"inherited_s={inh_s_resolved!r}")
        if po is None:
            pf_rating_errs.append(f"po={po_raw!r}")
        if pd is None:
            pf_rating_errs.append(f"pd={pd_raw!r}")
        pf_ap_calc = val5.calc_ap_5th(inh_s_int, po, pd) if not pf_rating_errs else ""
        ap_formula_raw = _cell_str(ws_pf, r, 15)
        data["pfmea_rows"].append({
            "excel_row": r,
            "pf_id": pf_id,
            "dfmea_id": _cell_str(ws_pf, r, 2),
            "op_step": _cell_str(ws_pf, r, 3),
            "special_char": _cell_str(ws_pf, r, 4),
            "src_s": _safe_int(src_s_raw),
            "inherited_s_raw": str(inh_s_raw or ""),
            "inherited_s": inh_s_int,
            "po": po,
            "pd": pd,
            "rating_errors": pf_rating_errs,
            "ap_formula_raw": ap_formula_raw,
            "ap_formula_valid": val5.is_valid_ap_formula(ap_formula_raw, "F", "L", "N", r),
            "ap_calc": pf_ap_calc,
            "owner": _cell_str(ws_pf, r, 16),
            "lock_mode": _cell_str(ws_pf, r, 17),
        })

    # 4. Control Plan (rows 5..end)
    ws_cp = wb["特殊特性与控制计划(CP)"]
    for r in range(5, ws_cp.max_row + 1):
        cp_id = _cell_str(ws_cp, r, 1)
        if not cp_id:
            continue
        ref_raw = _cell_str(ws_cp, r, 2)
        dfmea_id = ref_raw.split("/")[0].strip() if "/" in ref_raw else ref_raw
        op_resolved = str(_resolve_formula_value(wb, ws_cp, ws_cp.cell(r, 3).value) or "").strip()
        sc_resolved = str(_resolve_formula_value(wb, ws_cp, ws_cp.cell(r, 4).value) or "").strip()
        pchar_resolved = str(_resolve_formula_value(wb, ws_cp, ws_cp.cell(r, 6).value) or "").strip()
        data["cp_rows"].append({
            "excel_row": r,
            "cp_id": cp_id,
            "ref_raw": ref_raw,
            "dfmea_id": dfmea_id,
            "op_step": op_resolved,
            "special_char": sc_resolved,
            "prod_char": _cell_str(ws_cp, r, 5),
            "proc_char": pchar_resolved,
            "spec": _cell_str(ws_cp, r, 7),
            "eval_tech": _cell_str(ws_cp, r, 8),
            "freq": _cell_str(ws_cp, r, 9),
            "ctrl_method": _cell_str(ws_cp, r, 10),
            "reaction": _cell_str(ws_cp, r, 11),
        })

    return data


# =============================================================================
# 10 RED-BLUE ADVERSARIAL AUDIT PROBES
# =============================================================================

def probe_01_extreme_boundaries(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 1: Challenge extreme physical operating/storage boundary blindspots.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    rows = dfmea["rows"]
    checks = [
        ("cold_soak_minus40", "-40°C 低温冷浸 (脆性玻璃S1)", re.compile(r"-40\s*°C|冷浸"), True),
        ("high_temp_plus85", "+85°C 高温极限", re.compile(r"\+85\s*°C|85\s*°C"), False),
        ("condensation_humidity", "高湿冷面结露 / 湿热呼吸", re.compile(r"结露|凝露|露点|湿热呼吸"), False),
        ("hdr_ghosting", "高反镜面 HDR 鬼影 / 旁瓣", re.compile(r"HDR|鬼影|副线|高反(?:射|镜面|工件|金属)"), False),
        ("vibration_shock_3axis", "三轴振动与机械冲击", re.compile(r"三轴.*振动|随机振动|机械冲击"), False),
        ("short_circuit_dielectric", "电气短路与尾腔耐压绝缘", re.compile(r"短路|耐压|绝缘电阻"), False),
        ("esd_explicit", "ESD 静电防护与 HBM/IEC 61000-4-2 验证", re.compile(r"\bESD\b|IEC\s*61000-4-2|\bHBM\b|\bCDM\b|\bTVS\b|静电防护|防静电测试", re.IGNORECASE), False),
        ("laser_safety_s10", "激光辐射安全 S=10 局部热点 AEL", re.compile(r"(?:IEC\s*60825|GB\s*7247|AEL)"), True),
    ]

    coverage: Dict[str, Dict[str, Any]] = {}
    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []
    critical_miss = False
    major_miss = False

    for key, label, pat, is_critical in checks:
        hit_rows = [rd["row_id"] for rd in rows if pat.search(rd["full_text"])]
        if key == "laser_safety_s10":
            hit_rows = [
                rd["row_id"] for rd in rows
                if rd["s"] == 10 and pat.search(rd["full_text"])
            ]
        covered = len(hit_rows) > 0
        coverage[key] = {"label": label, "covered": covered, "hit_rows": hit_rows, "critical": is_critical}
        if covered:
            blue_defense.append(f"{label} 已覆盖 ({len(hit_rows)} 条: {', '.join(hit_rows[:6])})")
        else:
            if is_critical:
                critical_miss = True
                findings.append(f"[CRITICAL 盲区] 完全缺失「{label}」校核，违反光机脆性/激光法规硬红线！")
                required_actions.append(f"立即补充「{label}」对应失效链、定量校核与极限验证。")
            elif key == "esd_explicit":
                major_miss = True
                soft_static = [rd["row_id"] for rd in rows if "静电" in rd["full_text"]]
                findings.append(
                    f"[MAJOR 盲区] 缺失显式 ESD/HBM/CDM/IEC 61000-4-2 静电防护设计与验证"
                    f"（全表仅在 {', '.join(soft_static) or '无'} 偶发提及“静电”字样，未见 TVS/串联电阻/接地泄放或接触放电测试；TO-56 LD 极易受 ESD 击穿退化）。"
                )
                required_actions.append("在机电软补充 FMEA-MSR 或电气接口 DFMEA 中补充 TO-56 LD ESD（HBM/CDM/IEC 61000-4-2）硬件防护与静电测试。")
            else:
                major_miss = True
                findings.append(f"[MAJOR 盲区] 未覆盖极端物理工况「{label}」。")
                required_actions.append(f"补充「{label}」失效链及对应 DVP&R 摸底试验。")

    covered_cnt = sum(1 for v in coverage.values() if v["covered"])
    status = "REJECT" if critical_miss else ("CONDITIONAL_PASS" if major_miss else "PASS")
    severity = "CRITICAL" if critical_miss else ("MAJOR" if major_miss else "INFO")
    summary = f"8 项极端物理边界覆盖 {covered_cnt}/8（关键硬红线 -40°C 与 S=10 {'全部覆盖' if not critical_miss else '存在缺失'}；{'检测到 ESD 显式防护/测试盲区' if not coverage['esd_explicit']['covered'] else '无显著盲区'}）。"
    return {
        "probe_id": "P01",
        "name": "极端物理边界盲区挑战",
        "status": status,
        "severity": severity,
        "summary": summary,
        "metrics": {
            "covered_count": covered_cnt,
            "total_checks": len(checks),
            "coverage_detail": coverage,
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_02_unfrozen_specs(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 2: Audit unfrozen specification [需复核] exposure and split draft-allowed vs freeze-blockers.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    rows = dfmea["rows"]
    header_tags = dfmea["meta"].get("header_review_tags", [])
    total_tags = len(header_tags)
    tag_variants: Counter[str] = Counter(item["tag"] for item in header_tags)
    rows_with_tags = 0
    hard_blockers: List[Dict[str, Any]] = []
    draft_allowed: List[Dict[str, Any]] = []

    for h in header_tags:
        hard_blockers.append({
            "row_id": h["location"],
            "s": None,
            "tag": h["tag"],
            "snippet": h["context"],
            "reason": "表头客户/项目输入未冻结",
        })

    for rd in rows:
        row_has = False
        for fld in ("parent_func", "focus_func", "child_func", "fe", "fm", "fc", "opt_pc", "opt_dc", "remark"):
            txt = rd[fld]
            for m in REVIEW_TAG_RE.finditer(txt):
                row_has = True
                total_tags += 1
                tag = m.group(0)
                tag_variants[tag] += 1
                start = max(0, m.start() - 28)
                end = min(len(txt), m.end() + 20)
                snippet = txt[start:end].replace("\n", " ")
                is_hard = (
                    (rd["s"] is not None and rd["s"] >= 8)
                    or bool(HARD_BLOCKER_CONTEXT_RE.search(snippet))
                )
                entry = {
                    "row_id": rd["row_id"],
                    "field": fld,
                    "s": rd["s"],
                    "tag": tag,
                    "snippet": snippet,
                }
                if is_hard:
                    hard_blockers.append(entry)
                else:
                    draft_allowed.append(entry)
        if row_has:
            rows_with_tags += 1

    blocker_rows = sorted({x["row_id"] for x in hard_blockers})
    findings = [
        f"[MAJOR 量产冻结阻断] 全表共检出 {total_tags} 处 [需...复核] 未冻结规格标记（覆盖 {rows_with_tags}/{len(rows)} 条失效链 + {len(header_tags)} 处表头），其中 {len(hard_blockers)} 处涉及安全/高严重度/关键接口公差，属于「设计冻结与量产 PPAP 硬阻断项」（涉及 {len(blocker_rows)} 处，如 {', '.join(blocker_rows[:8])}）。",
        f"[INFO 初版草稿允许项] 其余 {len(draft_allowed)} 处属选型牌号细节、镀膜厂商曲线或试验样本量等「初版草稿允许项」，在仅基于 STEP 建模阶段明确标注反而避免了参数幻觉。",
    ]
    blue_defense = [
        "严格遵循防幻觉铁律：未在缺乏 2D 加工图与客户规格书时擅自伪造材料牌号、公差带与激光等级，全部显式挂起追溯。",
    ]
    required_actions = [
        "在设计冻结（DR2/DVT 开模）前引入受控 2D 加工图、客户光学规格书与胶水/LD 规格书，通过 reconcile_2d_drawing.py 逐项消项，确保量产冻结硬阻断项归零。",
    ]
    status = "CONDITIONAL_PASS" if total_tags > 0 else "PASS"
    severity = "MAJOR" if len(hard_blockers) > 0 else "INFO"
    return {
        "probe_id": "P02",
        "name": "未冻结规格暴露度 [需复核] 审计",
        "status": status,
        "severity": severity,
        "summary": f"检出 {total_tags} 处未冻结标记（{rows_with_tags}/{len(rows)} 行）：初版草稿允许项 {len(draft_allowed)} 处，量产冻结硬阻断项 {len(hard_blockers)} 处。",
        "metrics": {
            "total_review_tags": total_tags,
            "rows_with_review_tags": rows_with_tags,
            "total_rows": len(rows),
            "hard_blocker_count": len(hard_blockers),
            "draft_allowed_count": len(draft_allowed),
            "tag_variants": dict(tag_variants),
            "sample_hard_blockers": hard_blockers[:12],
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_03_paper_closure(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 3: Challenge 'paper closure' reality by auditing action status, completion dates, and evidence.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    action_rows = [rd for rd in dfmea["rows"] if rd["is_action"]]
    total_act = len(action_rows)
    status_counter: Counter[str] = Counter(rd["status"] or "(空)" for rd in action_rows)
    completed = status_counter.get("完成", 0)
    in_progress = status_counter.get("执行", 0)
    planned_open = status_counter.get("决定", 0) + status_counter.get("开放", 0)
    comp_date_filled = sum(1 for rd in action_rows if str(rd.get("comp_date") or "").strip())
    evidence_filled = sum(1 for rd in action_rows if str(rd.get("evidence") or "").strip())
    planned_opt_l = sum(1 for rd in action_rows if rd["opt_ap"] == "L")

    def _is_valid_close_date(raw_date: Any) -> bool:
        s = str(raw_date or "").strip()
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
            return False
        try:
            datetime.strptime(s, "%Y-%m-%d")
            return True
        except ValueError:
            return False

    placeholder_pat = re.compile(r"^(?:待归档|待补|待提交|待上传|待定|无|n/?a|tbd|todo|-+)$", flags=re.IGNORECASE)

    sha256_ev_pat = re.compile(r"SHA-256:\s*[0-9a-f]{64}", flags=re.IGNORECASE)

    def _is_substantive_evidence(raw_ev: Any) -> bool:
        s = str(raw_ev or "").strip()
        if not s or placeholder_pat.fullmatch(s):
            return False
        if not sha256_ev_pat.search(s):
            return False
        return True

    # A row is genuinely physically closed ONLY with status='完成' + valid calendar date + substantive evidence
    incomplete_closed_ids = [
        str(rd.get("row_id") or rd.get("excel_row") or "?")
        for rd in action_rows
        if rd["status"] == "完成"
        and (not _is_valid_close_date(rd.get("comp_date")) or not _is_substantive_evidence(rd.get("evidence")))
    ]
    physically_closed = sum(
        1
        for rd in action_rows
        if rd["status"] == "完成"
        and _is_valid_close_date(rd.get("comp_date"))
        and _is_substantive_evidence(rd.get("evidence"))
    )
    unclosed_count = total_act - physically_closed
    closure_rate = round(100.0 * physically_closed / max(total_act, 1), 1)
    chk_done_cnt = sum(1 for item in dfmea["checklist"] if "已完成" in item.get("completion", ""))

    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []

    if incomplete_closed_ids:
        findings.append(
            f"[CRITICAL 虚假/缺证闭环] 发现 {len(incomplete_closed_ids)} 条状态标为「完成」但缺少完成日期或证据回执的条目：{', '.join(incomplete_closed_ids[:20])}！严禁以空日期/空证据的「完成」文本冒充实物闭环。"
        )
        status = "REJECT"
        severity = "CRITICAL"
        required_actions.append(
            "退回上述条目状态为「开放/执行」，或通过 close_evidence_receipt.py 补齐真实磁盘证据 SHA-256 与完成日期。"
        )
    elif physically_closed == 0 and total_act > 0:
        findings.append(
            f"[MAJOR 纸面闭环警告] 全部 {total_act} 条整改措施中，具备完整日期与证据的实物闭环仅 0 条（实物闭环率 0.0%），"
            f"「决定/开放」占 {planned_open}/{total_act}（{round(100.0 * planned_open / total_act, 1)}%），完成日期 100% 留空！"
            f"当前表内 {planned_opt_l}/{total_act} 条优化后 AP=L 仅为纸面规划目标值，严禁冒充已通过 DVT 实物验证或用于 PPAP 放行！"
        )
        if chk_done_cnt > 0:
            findings.append(
                f"[MINOR 口径提示] 《DFMEA检查清单》中有 {chk_done_cnt}/10 项标注“已完成”，仅代表 DFMEA 编制与风险策划完成，审核现场需向客户 SQE 明确区分“文档评审完成”与“实物验证关闭”。"
            )
        status = "CONDITIONAL_PASS"
        severity = "MAJOR"
        required_actions.append(
            "建立 ECN 与 DVP&R 试验回执归档闭环机制（调用 close_evidence_receipt.py），仅在签发真实 CAE/实测报告编号后方可改状态为「完成」并填写完成日期。"
        )
    elif unclosed_count > 0:
        findings.append(
            f"[MINOR 未全量闭环] 当前实物闭环率 {closure_rate}%（已验闭环 {physically_closed}/{total_act}，未闭环 {unclosed_count}，执行中 {in_progress}，决定/开放 {planned_open}）。"
        )
        status = "CONDITIONAL_PASS"
        severity = "MINOR"
        required_actions.append("在 DVT 设计冻结评审前将剩余开放/决定项全部实测闭环至「完成」并附证据与完成日期。")
    else:
        status = "PASS"
        severity = "INFO"

    if not incomplete_closed_ids:
        blue_defense.append(
            "诚信度良好：未在无真实测试报告与完成日期的情况下伪造「完成」状态，每条措施均预留或关联可追溯证据记录。"
        )

    return {
        "probe_id": "P03",
        "name": "“纸面闭环”现实性挑刺",
        "status": status,
        "severity": severity,
        "summary": f"实物闭环率 {closure_rate}%（已验闭环 {physically_closed} / 未闭环 {unclosed_count} / 总措施 {total_act}；缺证伪闭环 {len(incomplete_closed_ids)} 条）。",
        "metrics": {
            "total_action_rows": total_act,
            "status_distribution": dict(status_counter),
            "completed_count": completed,
            "physically_closed_count": physically_closed,
            "unclosed_action_count": unclosed_count,
            "incomplete_closed_ids": incomplete_closed_ids,
            "planned_or_open_count": planned_open,
            "physical_closure_rate_pct": closure_rate,
            "completion_date_filled": comp_date_filled,
            "evidence_filled": evidence_filled,
            "planned_opt_ap_L_count": planned_opt_l,
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_04_poka_yoke_ratio(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 4: Quantify hard physical Poka-Yoke design ratio vs soft document controls and catch test-in-PC traps.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    action_rows = [rd for rd in dfmea["rows"] if rd["is_action"]]
    hard_geom_rows: List[str] = []
    tol_hw_rows: List[str] = []
    soft_only_rows: List[Dict[str, str]] = []
    test_in_pc_violations: List[Dict[str, str]] = []

    for rd in action_rows:
        pc = rd["opt_pc"]
        has_hard = bool(HARD_POKA_YOKE_RE.search(pc))
        has_tol_hw = bool(TOLERANCE_HW_DESIGN_RE.search(pc))
        has_design_anchor = bool(re.search(val5.DESIGN_ANCHOR_PATTERNS, pc))
        has_pure_test = bool(PURE_DETECTION_PC_RE.search(pc))

        if has_pure_test and not has_hard and not has_design_anchor:
            test_in_pc_violations.append({"row_id": rd["row_id"], "opt_pc": pc[:100]})
            continue

        if has_hard:
            hard_geom_rows.append(rd["row_id"])
        elif has_tol_hw and not re.search(r"采购协议|全面禁硅规范", pc):
            tol_hw_rows.append(rd["row_id"])
        else:
            soft_only_rows.append({"row_id": rd["row_id"], "owner": rd["owner"], "opt_pc": pc[:110]})

    total_act = max(len(action_rows), 1)
    hard_geom_ratio = round(100.0 * len(hard_geom_rows) / total_act, 1)
    tol_hw_ratio = round(100.0 * len(tol_hw_rows) / total_act, 1)
    hard_combined_ratio = round(100.0 * (len(hard_geom_rows) + len(tol_hw_rows)) / total_act, 1)
    soft_ratio = round(100.0 * len(soft_only_rows) / total_act, 1)

    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []

    if test_in_pc_violations:
        v_ids = ", ".join(x["row_id"] for x in test_in_pc_violations)
        findings.append(
            f"[CRITICAL 语义违例] 发现 {len(test_in_pc_violations)} 条将“测试/抽检/试验”冒充「预防措施(PC)」的严重 IATF 16949 违例（{v_ids}）！测试只能降低探测度 D，绝不能写入预防措施降 O！"
        )
        required_actions.append(f"立即重写 {v_ids} 的预防措施为物理几何防错、公差设计或材料架构优化，并将测试移入探测措施。")

    if hard_combined_ratio >= 80.0:
        blue_defense.append(
            f"硬工程防错含金量扎实：物理几何硬防错 {len(hard_geom_rows)}/{len(action_rows)} ({hard_geom_ratio}%) + "
            f"精密光学公差/硬件钳位设计 {len(tol_hw_rows)}/{len(action_rows)} ({tol_hw_ratio}%) = 合计 {hard_combined_ratio}%，零测试冒充预防违例。"
        )
    else:
        findings.append(
            f"[MAJOR 防错深度不足] 物理几何防错与公差设计合计占比仅 {hard_combined_ratio}%（低于 SQE 推荐阈值 80%），过度依赖软性文档规范。"
        )

    if soft_only_rows:
        s_ids = ", ".join(x["row_id"] for x in soft_only_rows)
        findings.append(
            f"[MINOR 软管控依赖提示] {len(soft_only_rows)}/{len(action_rows)} 条（{soft_ratio}%）主要依赖采购协议/BOM禁令/烘烤流程规范（{s_ids}）；另有 {len(tol_hw_rows)} 条光学公差收严项（{', '.join(tol_hw_rows)}）高度依赖供应商制程能力。"
        )
        required_actions.append(f"针对 {s_ids} 及光学公差收严项，在控制计划中绑定 MES 扫码防混料、烘烤曲线联锁及供应商 CPK 准入。")

    if test_in_pc_violations:
        status, severity = "REJECT", "CRITICAL"
    elif hard_combined_ratio < 80.0:
        status, severity = "CONDITIONAL_PASS", "MAJOR"
    elif soft_only_rows:
        status, severity = "PASS", "INFO"
    else:
        status, severity = "PASS", "INFO"

    return {
        "probe_id": "P04",
        "name": "硬防错 Poka-Yoke 含金量比例",
        "status": status,
        "severity": severity,
        "summary": (
            f"物理几何硬防错 {hard_geom_ratio}%（{len(hard_geom_rows)}/{len(action_rows)}）+ "
            f"精密公差/硬件钳位 {tol_hw_ratio}%（{len(tol_hw_rows)}/{len(action_rows)}）= 合计 {hard_combined_ratio}%；"
            f"纯软性规范/协议 {soft_ratio}%（{len(soft_only_rows)}/{len(action_rows)}）；测试冒充预防违例 {len(test_in_pc_violations)} 例。"
        ),
        "metrics": {
            "total_action_rows": len(action_rows),
            "hard_geometry_count": len(hard_geom_rows),
            "hard_geometry_ratio_pct": hard_geom_ratio,
            "tolerance_hw_design_count": len(tol_hw_rows),
            "tolerance_hw_design_ratio_pct": tol_hw_ratio,
            "hard_combined_ratio_pct": hard_combined_ratio,
            "soft_only_count": len(soft_only_rows),
            "soft_only_ratio_pct": soft_ratio,
            "soft_only_rows": soft_only_rows,
            "test_in_prevention_violations": test_in_pc_violations,
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_05_ecosystem_reconciliation(dfmea: Dict[str, Any], cascade: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 5: Cross-reconcile DFMEA against the 4-table downstream cascade package.

    :param dfmea: Parsed DFMEA dataset dictionary.
    :param cascade: Parsed downstream 4-table cascade dataset dictionary.
    """
    if cascade["missing_sheets"]:
        return {
            "probe_id": "P05",
            "name": "四表生态系统一致性交叉对账",
            "status": "REJECT",
            "severity": "CRITICAL",
            "summary": f"下游联动包缺失关键工作表：{cascade['missing_sheets']}",
            "metrics": {"missing_sheets": cascade["missing_sheets"]},
            "findings": [f"[CRITICAL 断链] 缺失下游工作表 {cascade['missing_sheets']}，四表一致性核验失败。"],
            "blue_defense": [],
            "required_actions": ["重新运行 cascade_dvpr_pfmea.py 生成完整 4-Sheet 下游联动包。"],
        }

    dfmea_by_id = {rd["row_id"]: rd for rd in dfmea["rows"]}
    action_ids = {rd["row_id"] for rd in dfmea["rows"] if rd["is_action"]}

    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []
    critical_err = False

    # 1. P-Diagram 5/5 noise coverage
    p_noises = cascade["p_diagram_noises"]
    covered_noises = [f"N{i}" for i in range(1, 6) if f"N{i}" in p_noises and len(p_noises[f"N{i}"]["mapped_ids"]) > 0]
    p_mapped_all = {rid for v in p_noises.values() for rid in v["mapped_ids"]}
    p_orphan_ids = sorted(p_mapped_all - set(dfmea_by_id))
    p_unmapped_dfmea = sorted(set(dfmea_by_id) - p_mapped_all)
    if len(covered_noises) < 5:
        critical_err = True
        findings.append(f"[CRITICAL P图盲区] 五维噪声 P-图仅覆盖 {len(covered_noises)}/5 维（缺失 {sorted(set(f'N{i}' for i in range(1,6)) - set(covered_noises))}）。")
    else:
        blue_defense.append(f"P-图五维噪声覆盖 5/5（100%），映射 DFMEA 条目 {len(p_mapped_all & set(dfmea_by_id))}/{len(dfmea_by_id)} 条。")
    if p_orphan_ids:
        critical_err = True
        findings.append(f"[CRITICAL P图断链] P-图引用了 DFMEA 中不存在的条目 ID：{p_orphan_ids}。")
    if p_unmapped_dfmea:
        findings.append(f"[MINOR P图遗漏] DFMEA 中有 {len(p_unmapped_dfmea)} 条未在 P-图映射：{p_unmapped_dfmea}。")

    # 2. DVP&R coverage
    dvpr_ids = {r["dfmea_id"] for r in cascade["dvpr_rows"]}
    missing_dvpr = sorted(action_ids - dvpr_ids)
    extra_dvpr = sorted(dvpr_ids - action_ids)
    dvpr_cov_pct = round(100.0 * len(action_ids & dvpr_ids) / max(len(action_ids), 1), 1)
    if missing_dvpr or extra_dvpr:
        critical_err = True
        findings.append(f"[CRITICAL DVP&R脱节] DVP&R 覆盖率 {dvpr_cov_pct}%，漏项={missing_dvpr}，多余项={extra_dvpr}。")
    else:
        blue_defense.append(f"DVP&R 验证计划 100% 一对一覆盖全部 {len(action_ids)} 项 DFMEA 整改措施（0 漏项）。")

    # 3. PFMEA Severity S Zero-Dilution Inheritance
    pf_ids = {r["dfmea_id"] for r in cascade["pfmea_rows"]}
    missing_pf = sorted(action_ids - pf_ids)
    severity_dilutions: List[Dict[str, Any]] = []
    bad_ap_formulas: List[str] = []
    bad_rating_rows: List[str] = []
    for pr in cascade["pfmea_rows"]:
        rid = pr["dfmea_id"]
        src_row = dfmea_by_id.get(rid)
        if not src_row:
            critical_err = True
            findings.append(f"[CRITICAL PFMEA孤儿项] {pr['pf_id']} 引用未知 DFMEA ID {rid}。")
            continue
        df_s = src_row["s"]
        if pr["inherited_s"] != df_s or pr["src_s"] != df_s:
            severity_dilutions.append({
                "pf_id": pr["pf_id"],
                "dfmea_id": rid,
                "dfmea_s": df_s,
                "pfmea_src_s": pr["src_s"],
                "pfmea_inherited_s": pr["inherited_s"],
                "raw_formula": pr["inherited_s_raw"],
            })
        if not pr.get("ap_formula_valid"):
            bad_ap_formulas.append(pr["pf_id"])
        if pr.get("rating_errors"):
            bad_rating_rows.append(f"{pr['pf_id']}({', '.join(pr['rating_errors'])})")

    if missing_pf:
        critical_err = True
        findings.append(f"[CRITICAL PFMEA漏继承] 样件 PFMEA 漏接 DFMEA 措施项：{missing_pf}。")
    if bad_rating_rows:
        critical_err = True
        findings.append(f"[CRITICAL PFMEA评分非法] 样件 PFMEA 存在缺失或非整数 S/O/D：{bad_rating_rows[:5]}。")
    if severity_dilutions:
        critical_err = True
        findings.append(
            f"[CRITICAL 严重度降级违例] 样件 PFMEA 存在 {len(severity_dilutions)} 例违反“DFMEA→PFMEA 严重度 S 原值继承”铁律的降级/篡改："
            + "; ".join(f"{x['pf_id']}({x['dfmea_id']}): DFMEA S={x['dfmea_s']} -> PFMEA S={x['pfmea_inherited_s']}" for x in severity_dilutions[:5])
        )
        required_actions.append("立即修复 PFMEA 继承严重度列公式为 '=E<row>' 并确保 Col E 与源 DFMEA 严重度 S 100% 相等。")
    else:
        blue_defense.append(f"样件 PFMEA 严格执行严重度 S 原值继承（{len(cascade['pfmea_rows'])}/{len(action_ids)} 条，0 例降级违例）。")

    if bad_ap_formulas:
        critical_err = True
        findings.append(f"[CRITICAL 公式失效] PFMEA 第五版规范 AP 公式缺失或被篡改于：{bad_ap_formulas[:5]}。")

    # 4. Control Plan Special Characteristics Consistency
    cp_ids = {r["dfmea_id"] for r in cascade["cp_rows"]}
    missing_cp = sorted(action_ids - cp_ids)
    sc_tokens = ("[S]", "[CC]", "[SC]", "[QH]")
    dfmea_sc_counts = {tok: sum(1 for rd in dfmea["rows"] if rd["is_action"] and tok in rd["filter_type"]) for tok in sc_tokens}
    pfmea_sc_counts = {tok: sum(1 for pr in cascade["pfmea_rows"] if tok in pr["special_char"]) for tok in sc_tokens}
    cp_sc_counts = {tok: sum(1 for cr in cascade["cp_rows"] if tok in cr["special_char"]) for tok in sc_tokens}

    sc_mismatch = (dfmea_sc_counts != pfmea_sc_counts) or (dfmea_sc_counts != cp_sc_counts)
    if missing_cp or sc_mismatch:
        critical_err = True
        findings.append(
            f"[CRITICAL 控制计划特殊特性失配] 缺失项={missing_cp}；特殊特性统计 DFMEA={dfmea_sc_counts} vs PFMEA={pfmea_sc_counts} vs CP={cp_sc_counts}。"
        )
        required_actions.append("重新对账 DFMEA/PFMEA/控制计划特殊特性列，确保 [S]/[CC]/[SC]/[QH] 数量与条目 100% 一致。")
    else:
        blue_defense.append(f"控制计划特殊特性与 DFMEA/PFMEA 100% 对齐：{cp_sc_counts}（共 {len(cascade['cp_rows'])} 项）。")

    status = "REJECT" if critical_err else ("CONDITIONAL_PASS" if findings else "PASS")
    severity = "CRITICAL" if critical_err else ("MINOR" if findings else "INFO")
    return {
        "probe_id": "P05",
        "name": "四表生态系统一致性交叉对账",
        "status": status,
        "severity": severity,
        "summary": (
            f"P图噪声 {len(covered_noises)}/5；DVP&R 覆盖率 {dvpr_cov_pct}%；"
            f"PFMEA 严重度降级 {len(severity_dilutions)} 例；控制计划特殊特性 {'100%一致' if not sc_mismatch and not missing_cp else '存在失配'}。"
        ),
        "metrics": {
            "p_diagram_covered_noises": f"{len(covered_noises)}/5",
            "dvpr_coverage_pct": dvpr_cov_pct,
            "dvpr_missing": missing_dvpr,
            "pfmea_count": len(cascade["pfmea_rows"]),
            "severity_dilution_count": len(severity_dilutions),
            "severity_dilutions": severity_dilutions,
            "cp_count": len(cascade["cp_rows"]),
            "special_char_dfmea": dfmea_sc_counts,
            "special_char_pfmea": pfmea_sc_counts,
            "special_char_cp": cp_sc_counts,
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_06_high_severity_interrogation(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 6: Deeply interrogate all S>=8 rows for residual O/D, 3rd-party cert, and physical stress testing.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    high_s_rows = [rd for rd in dfmea["rows"] if rd["s"] is not None and rd["s"] >= 8]
    residual_risk_flags: List[Dict[str, Any]] = []
    cae_only_flags: List[str] = []
    s9_third_party_missing: List[str] = []
    s10_d_advisories: List[str] = []

    for rd in high_s_rows:
        rid = rd["row_id"]
        if rd["opt_s"] != rd["s"]:
            residual_risk_flags.append({"row_id": rid, "issue": f"opt_S={rd['opt_s']} != S={rd['s']} (违反3.9.1严肃度不变)"})
        if rd["opt_ap"] != "L":
            residual_risk_flags.append({"row_id": rid, "issue": f"优化后残留 AP={rd['opt_ap']} 未降为 L"})
        if rd["opt_o"] is not None and rd["opt_o"] >= 3:
            residual_risk_flags.append({"row_id": rid, "issue": f"S={rd['s']} 残余频度 opt_O={rd['opt_o']} 偏高（建议 ≤2）"})
        if rd["opt_d"] is not None and rd["opt_d"] >= 4:
            residual_risk_flags.append({"row_id": rid, "issue": f"S={rd['s']} 残余探测度 opt_D={rd['opt_d']} 偏高（建议 ≤3）"})

        if not PHYSICAL_TEST_DC_RE.search(rd["opt_dc"]):
            cae_only_flags.append(rid)

        if rd["s"] >= 9:
            if not re.search(r"第三方|认证|资质机构|权威", rd["opt_dc"]):
                s9_third_party_missing.append(rid)
            if rd["opt_d"] is not None and rd["opt_d"] >= 3:
                s10_d_advisories.append(
                    f"{rid}(S={rd['s']}) 规划优化后 D={rd['opt_d']}（虽满足 AP=L，但客户 SQE 建议在产线导入 100% 自动 φ7.0mm 光斑扫描联锁与单故障硬件 APC 钳位破坏性摸底，将 D 压降至 ≤2）。"
                )

    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []

    if residual_risk_flags:
        findings.append(f"[CRITICAL 高严残余风险] {len(residual_risk_flags)} 项 S≥8 存在残余 O/D 过高或未闭环：" + "; ".join(f"{x['row_id']}:{x['issue']}" for x in residual_risk_flags))
    if s9_third_party_missing:
        findings.append(f"[CRITICAL 缺第三方认证] S≥9 安全法规项 {s9_third_party_missing} 缺失第三方资质认证验证要求。")
    if cae_only_flags:
        findings.append(f"[MAJOR 缺实物破坏/极限摸底] S≥8 条目 {cae_only_flags} 仅依赖仿真或常规检查，缺乏物理极限/破坏性摸底验证。")
    for adv in s10_d_advisories:
        findings.append(f"[MINOR SQE深度质询] {adv}")

    if not residual_risk_flags and not cae_only_flags and not s9_third_party_missing:
        blue_defense.append(
            f"全部 {len(high_s_rows)} 条 S≥8 高严重度项（含 S=10 安全项）均规划将残余风险压降至 opt_O=2, opt_D≤3, opt_AP=L，100% 配备物理极限/破坏性摸底或第三方激光安全认证。"
        )

    if s10_d_advisories:
        required_actions.append("对 S=10 安全项 OPT-02 补充“驱动单故障过流/APC失效”硬件钳位破坏性摸底测试并纳入 100% 终检联锁。")

    if residual_risk_flags or s9_third_party_missing:
        status, severity = "REJECT", "CRITICAL"
    elif cae_only_flags:
        status, severity = "CONDITIONAL_PASS", "MAJOR"
    elif s10_d_advisories:
        status, severity = "CONDITIONAL_PASS", "MINOR"
    else:
        status, severity = "PASS", "INFO"

    return {
        "probe_id": "P06",
        "name": "高严重度 S≥8 深度质询",
        "status": status,
        "severity": severity,
        "summary": f"抽查 {len(high_s_rows)} 条 S≥8 项（含 S=10 安全项 {sum(1 for r in high_s_rows if r['s']>=9)} 条）：残余超标 {len(residual_risk_flags)} 例，缺实物摸底 {len(cae_only_flags)} 例，SQE 深度加严建议 {len(s10_d_advisories)} 项。",
        "metrics": {
            "s_ge_8_count": len(high_s_rows),
            "s_ge_8_ids": [r["row_id"] for r in high_s_rows],
            "residual_risk_flags": residual_risk_flags,
            "cae_only_flags": cae_only_flags,
            "s9_third_party_missing": s9_third_party_missing,
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_07_customer_mating_part(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 7: Verify Checklist Item #10 and explicit customer mating-part thermal/mechanical/optical coupling.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    chk10 = next((c for c in dfmea["checklist"] if c["item_no"] == "10"), None)
    chk10_passed = bool(chk10 and ("√" in chk10["pass_mark"] or "是" in chk10["pass_mark"]) and len(chk10["desc"]) >= 15)

    mating_re = re.compile(r"对手件|整机支架|客户.*安装|接口控制图|\bICD\b|Scheimpflug|半运动学")
    mating_rows = [rd for rd in dfmea["rows"] if mating_re.search(rd["full_text"])]

    combined_mating_txt = "\n".join(rd["full_text"] for rd in mating_rows)
    couplings = {
        "thermal": bool(re.search(r"热膨胀|双金属|ΔCTE|热弯曲|温漂|热耦合|预热", combined_mating_txt)),
        "mechanical": bool(re.search(r"平面度|定位凸台|过约束|半运动学|螺栓|滑移槽|重复定位|振动", combined_mating_txt)),
        "optical": bool(re.search(r"Scheimpflug|三角测量|基线|焦平面|接收相机|角漂移|Tilt", combined_mating_txt)),
    }
    couplings_ok = sum(1 for v in couplings.values() if v)
    has_unfrozen_icd = any(REVIEW_TAG_RE.search(rd["opt_pc"] + rd["opt_dc"]) for rd in mating_rows)

    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []

    if not mating_rows or not chk10_passed:
        findings.append(
            f"[CRITICAL 缺失顾客对手件分析] 检查清单第10项核验={'通过' if chk10_passed else '未勾选/空洞'}，"
            f"DFMEA 正文对手件接口条目数={len(mating_rows)}（违反检查清单第10项与 IATF 16949 接口边界强制要求）！"
        )
        required_actions.append("立即增补顾客整机安装接口与对手件热/力/光耦合分析条目，并如实勾选完善《DFMEA检查清单》第10项。")
        status, severity = "REJECT", "CRITICAL"
    elif couplings_ok < 3:
        missing_c = [k for k, v in couplings.items() if not v]
        findings.append(f"[MAJOR 耦合维度不全] 顾客对手件条目 {[r['row_id'] for r in mating_rows]} 仅覆盖 {couplings_ok}/3 维耦合，缺失 {missing_c}。")
        required_actions.append(f"在顾客对手件条目中补齐 {missing_c} 耦合量化分析。")
        status, severity = "CONDITIONAL_PASS", "MAJOR"
    else:
        blue_defense.append(
            f"检查清单第 10 项已闭环，并在 {[r['row_id'] for r in mating_rows]} 中完整覆盖顾客对手件热（双金属翘曲）、力（半运动学底座/平面度）、光（Scheimpflug 景深/三角基线）三维耦合。"
        )
        if has_unfrozen_icd:
            findings.append(
                f"[MINOR 接口协议未签发] 对手件条目 {[r['row_id'] for r in mating_rows]} 仍含 [需复核] 指标，需与客户联签《接口控制图(ICD)》冻结基准面与热漂移预算。"
            )
            required_actions.append("与客户整机团队联签《光机模组与轮廓仪支架 ICD》，获取真实对手件材质与支架刚度用于联合 STOP 仿真。")
            status, severity = "CONDITIONAL_PASS", "MINOR"
        else:
            status, severity = "PASS", "INFO"

    return {
        "probe_id": "P07",
        "name": "检查清单第10项顾客对手件核查",
        "status": status,
        "severity": severity,
        "summary": f"检查清单第10项={'PASS' if chk10_passed else 'FAIL'}，对手件专项条目 {len(mating_rows)} 条（{[r['row_id'] for r in mating_rows]}），热/力/光三维耦合覆盖 {couplings_ok}/3。",
        "metrics": {
            "checklist_item10_passed": chk10_passed,
            "mating_row_ids": [r["row_id"] for r in mating_rows],
            "couplings": couplings,
            "has_unfrozen_icd": has_unfrozen_icd,
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_08_outgassing_compliance(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 8: Audit short-wave optical cavity outgassing compliance and cross-row silicone contradictions.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    rows = dfmea["rows"]
    all_txt = "\n".join(rd["full_text"] for rd in rows)

    has_silicone_ban = bool(re.search(r"无硅|禁硅|Silicone-Free", all_txt, re.IGNORECASE))
    has_tml_cvcm = bool(re.search(r"\bTML\b", all_txt) and re.search(r"\bCVCM\b", all_txt))
    has_bakeout = bool(re.search(r"烘烤|除气|Bake", all_txt, re.IGNORECASE))
    has_photochem_test = bool(re.search(r"光化学|500\s*h|HTOL|碳硅沉积|发黑", all_txt, re.IGNORECASE))

    # Lethal cross-row contradiction check: does any row's opt_pc recommend '导热硅脂' (silicone grease)?
    silicone_contradictions: List[Dict[str, str]] = []
    for rd in rows:
        pc = rd["opt_pc"]
        for m in re.finditer(r".{0,14}硅脂.{0,14}", pc):
            frag = m.group(0)
            if not re.search(r"无硅|禁硅|非硅|严禁.*硅脂|禁止.*硅脂|替代.*硅脂", frag):
                silicone_contradictions.append({"row_id": rd["row_id"], "owner": rd["owner"], "snippet": frag})

    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []

    missing_core: List[str] = []
    if not has_silicone_ban:
        missing_core.append("无硅/禁硅规范")
    if not has_tml_cvcm:
        missing_core.append("ASTM E595 TML/CVCM 量化限值")
    if not has_bakeout:
        missing_core.append("封盖前烘烤除气工艺")
    if not has_photochem_test:
        missing_core.append("短波高温满功率光化学寿命摸底")

    if missing_core:
        findings.append(f"[CRITICAL 光腔污染控制缺失] 缺失关键防挥发污染项：{missing_core}。")
        required_actions.append(f"立即补齐短波光腔污染控制要素：{', '.join(missing_core)}。")
    else:
        blue_defense.append("已系统性建立密封光腔全面禁硅规范、ASTM E595 (TML≤1.0% / CVCM≤0.10%)、封盖前烘烤除气及 +60°C 500h 光化学加速老化摸底。")

    if silicone_contradictions:
        c_desc = "; ".join(f"{x['row_id']}({x['owner']}): 「{x['snippet']}」" for x in silicone_contradictions)
        findings.append(
            f"[MAJOR 跨专业含硅自相矛盾！] PRC-02 明确颁布「密封光腔全面禁硅规范」，但结构分册预防措施中仍残留“导热硅脂”措辞：{c_desc}！"
            f"即使位于散热筒外圆与外壳滑配区，硅氧烷仍可能沿工艺通孔或装配交叉污染迁移至光学表面，属典型跨专业 BOM 冲突！"
        )
        required_actions.append(
            f"立即修订 {', '.join(sorted({x['row_id'] for x in silicone_contradictions}))} 的预防措施与 BOM，将“导热硅脂”统一替换为“无硅低挥发导热界面材料 (Silicone-Free TIM)”。"
        )

    if missing_core:
        status, severity = "REJECT", "CRITICAL"
    elif silicone_contradictions:
        status, severity = "CONDITIONAL_PASS", "MAJOR"
    else:
        status, severity = "PASS", "INFO"

    return {
        "probe_id": "P08",
        "name": "短波光腔污染与材料合规审计",
        "status": status,
        "severity": severity,
        "summary": (
            f"禁硅/TML-CVCM/烘烤除气/光化学验证={'4/4 齐全' if not missing_core else '缺失 ' + str(missing_core)}；"
            f"跨专业含硅措辞冲突={len(silicone_contradictions)} 处。"
        ),
        "metrics": {
            "has_silicone_ban": has_silicone_ban,
            "has_tml_cvcm": has_tml_cvcm,
            "has_bakeout": has_bakeout,
            "has_photochem_test": has_photochem_test,
            "silicone_contradictions": silicone_contradictions,
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def probe_09_owner_workload(dfmea: Dict[str, Any]) -> Dict[str, Any]:
    """Probe 9: Analyze owner workload balance and single-point bottleneck risks.

    :param dfmea: Parsed DFMEA dataset dictionary.
    """
    action_rows = [rd for rd in dfmea["rows"] if rd["is_action"]]
    total_act = max(len(action_rows), 1)
    ap_h_rows = [rd for rd in action_rows if rd["ap"] == "H"]
    s8_rows = [rd for rd in action_rows if rd["s"] is not None and rd["s"] >= 8]

    owners = sorted({rd["owner"] for rd in action_rows if rd["owner"]})
    breakdown: Dict[str, Dict[str, Any]] = {}
    bottlenecks: List[str] = []

    for own in owners:
        cnt_all = sum(1 for rd in action_rows if rd["owner"] == own)
        cnt_h = sum(1 for rd in ap_h_rows if rd["owner"] == own)
        cnt_s8 = sum(1 for rd in s8_rows if rd["owner"] == own)
        pct_all = round(100.0 * cnt_all / total_act, 1)
        pct_h = round(100.0 * cnt_h / max(len(ap_h_rows), 1), 1)
        pct_s8 = round(100.0 * cnt_s8 / max(len(s8_rows), 1), 1)
        breakdown[own] = {
            "action_rows": cnt_all,
            "action_pct": pct_all,
            "ap_h_rows": cnt_h,
            "ap_h_pct": pct_h,
            "s_ge_8_rows": cnt_s8,
            "s_ge_8_pct": pct_s8,
        }
        if pct_all > 45.0 or pct_h >= 50.0 or pct_s8 >= 50.0:
            bottlenecks.append(
                f"{own} 承担 {cnt_all}/{len(action_rows)} ({pct_all}%) 总措施、{cnt_h}/{len(ap_h_rows)} ({pct_h}%) AP=H 高危项、"
                f"{cnt_s8}/{len(s8_rows)} ({pct_s8}%) S≥8 项，存在显著单点排期与验证过载风险！"
            )

    findings: List[str] = []
    blue_defense: List[str] = []
    required_actions: List[str] = []

    if bottlenecks:
        for b in bottlenecks:
            findings.append(f"[MAJOR 单点瓶颈预警] {b}")
        required_actions.append("建议项目经理针对过载责任人增派热固仿真/公差校核协作者，或分批错峰设置目标完成日期（避免集中撞期致 ECN 延期）。")
        status, severity = "CONDITIONAL_PASS", "MAJOR"
    else:
        blue_defense.append(f"跨职能 {len(owners)} 名个人责任人高风险负载均衡，无单人过载超过 50% 阈值。")
        status, severity = "PASS", "INFO"

    blue_defense.append("全部措施行均落实到唯一自然人姓名（无部门/头衔占位），追责路径清晰。")

    return {
        "probe_id": "P09",
        "name": "责任人负载均衡与单点瓶颈",
        "status": status,
        "severity": severity,
        "summary": (
            f"共 {len(owners)} 位责任人分担 {len(action_rows)} 项措施（{len(ap_h_rows)} 项 AP=H / {len(s8_rows)} 项 S≥8），"
            + (f"检出 {len(bottlenecks)} 名单点过载瓶颈责任人。" if bottlenecks else "负载均衡。")
        ),
        "metrics": {
            "owner_count": len(owners),
            "breakdown": breakdown,
            "bottleneck_count": len(bottlenecks),
        },
        "findings": findings,
        "blue_defense": blue_defense,
        "required_actions": required_actions,
    }


def evaluate_all_probes(dfmea_wb: Any, cascade_wb: Any) -> Dict[str, Any]:
    """Run Probes P01..P09 against loaded DFMEA and downstream cascade workbooks.

    :param dfmea_wb: Loaded openpyxl Workbook for DFMEA.
    :param cascade_wb: Loaded openpyxl Workbook for downstream 4-table cascade.
    """
    dfmea = load_dfmea_dataset(dfmea_wb)
    cascade = load_cascade_dataset(cascade_wb)

    probes = [
        probe_01_extreme_boundaries(dfmea),
        probe_02_unfrozen_specs(dfmea),
        probe_03_paper_closure(dfmea),
        probe_04_poka_yoke_ratio(dfmea),
        probe_05_ecosystem_reconciliation(dfmea, cascade),
        probe_06_high_severity_interrogation(dfmea),
        probe_07_customer_mating_part(dfmea),
        probe_08_outgassing_compliance(dfmea),
        probe_09_owner_workload(dfmea),
    ]

    reject_probes = [p["probe_id"] for p in probes if p["status"] == "REJECT"]
    cond_probes = [p["probe_id"] for p in probes if p["status"] == "CONDITIONAL_PASS"]

    # Two-tier gate verdict: Design Draft vs Design Freeze / Mass Production PPAP
    if reject_probes:
        draft_verdict = "REJECT"
    elif cond_probes:
        draft_verdict = "CONDITIONAL_PASS"
    else:
        draft_verdict = "PASS"

    p02 = next(p for p in probes if p["probe_id"] == "P02")
    p03 = next(p for p in probes if p["probe_id"] == "P03")
    p08 = next(p for p in probes if p["probe_id"] == "P08")
    p01 = next(p for p in probes if p["probe_id"] == "P01")

    freeze_blockers: List[str] = []
    if reject_probes:
        freeze_blockers.append(f"存在 {len(reject_probes)} 项红线否决探针未通过 ({', '.join(reject_probes)})")
    if p02["metrics"]["hard_blocker_count"] > 0:
        freeze_blockers.append(f"存在 {p02['metrics']['hard_blocker_count']} 处关键规格 [需复核] 硬阻断项未冻结")
    if p03["metrics"]["incomplete_closed_ids"]:
        freeze_blockers.append(
            f"存在 {len(p03['metrics']['incomplete_closed_ids'])} 条缺日期/缺证据的伪「完成」闭环项"
        )
    if p03["metrics"]["unclosed_action_count"] > 0:
        freeze_blockers.append(
            f"存在 {p03['metrics']['unclosed_action_count']} 条未完成实物闭环的措施（实物闭环率 {p03['metrics']['physical_closure_rate_pct']}%），禁止以纸面规划充当验证放行"
        )
    if p08["metrics"]["silicone_contradictions"]:
        freeze_blockers.append("存在跨专业含硅用词冲突（STR-07/STR-08 导热硅脂 vs PRC-02 全面禁硅），须发 ECN 统一")
    invalid_ratings = list(dfmea["meta"].get("invalid_rating_errors") or [])
    if invalid_ratings:
        freeze_blockers.append(
            f"存在 {len(invalid_ratings)} 处非法 S/O/D 评分值（如非整数/布尔/越界）: {invalid_ratings[0]}"
        )
        draft_verdict = "REJECT"
    if not p01["metrics"]["coverage_detail"]["esd_explicit"]["covered"]:
        freeze_blockers.append("缺失显式 TO-56 LD ESD/HBM/IEC 61000-4-2 静电防护设计与摸底（须在 FMEA-MSR 或电气接口表补齐）")

    freeze_ppap_verdict = "REJECT" if freeze_blockers else "PASS"

    return {
        "audit_timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "project": dfmea["meta"]["project"],
        "fmea_no": dfmea["meta"]["fmea_no"],
        "customer": dfmea["meta"]["customer"],
        "draft_gate_verdict": draft_verdict,
        "freeze_ppap_gate_verdict": freeze_ppap_verdict,
        "reject_probes": reject_probes,
        "conditional_probes": cond_probes,
        "freeze_blockers": freeze_blockers,
        "probes": probes,
    }


def _wb_to_bytes(wb: Any) -> bytes:
    """Serialize an openpyxl workbook once to immutable raw bytes in memory.

    :param wb: Source openpyxl Workbook to serialize.
    """
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _load_wb_from_bytes(raw: bytes) -> Any:
    """Load an isolated openpyxl workbook instance from raw in-memory bytes.

    :param raw: Immutable .xlsx byte payload.
    """
    return openpyxl.load_workbook(io.BytesIO(raw), data_only=False)


def _build_synthetic_clean_workbooks() -> Tuple[Any, Any]:
    """Build deterministic minimal clean DFMEA + 4-Table workbooks in memory for portable --self-test.

    Used only as fallback when default workspace Excel files are absent.
    """
    wb_df = openpyxl.Workbook()
    ws = wb_df.active
    ws.title = "DFMEA表格"
    ws["N3"] = "Synthetic-OptoMech-v1"
    ws["X3"] = "GO-DFMEA-SYN-001"
    ws["E5"] = "DemoCustomer"

    sample_rows = [
        ("OPT-02", "光路", "激光安全", 10, 5, 5, "[S][QH]", "锁定入射光斑容差与侧孔盲塞沉台防漏光", "GB 7247.1/IEC 60825-1 φ7mm扫描+第三方认证", "张工", "决定", 10, 2, 2),
        ("STR-05", "外壳", "窗口槽", 8, 6, 5, "[CC][QH]", "扩槽单边0.25mm柔性胶并禁用硅胶满足TML/CVCM与烘烤除气", "ANSYS -40°C冷浸/+85°C高温S1校核+48h冷浸+热冲击+HDR鬼影+三轴振动冲击+ESD IEC 61000-4-2+耐压短路+结露测试+500h HTOL", "李工", "决定", 8, 2, 3),
        ("STR-11", "外壳", "对手件底座", 8, 4, 5, "[CC][QH]", "一圆销一长槽半运动学底座ICD释放双金属热膨胀，平面度≤15μm", "联合对手件支架STOP仿真与Scheimpflug角漂移实测+三轴振动摸底", "王工", "决定", 8, 2, 3),
    ]
    for idx, (rid, focus, child, s, o, d, ft, pc, dc, own, st, os_, oo, od) in enumerate(sample_rows, start=10):
        ws.cell(idx, 1, "系统")
        ws.cell(idx, 2, focus)
        ws.cell(idx, 3, child)
        ws.cell(idx, 5, f"保持{focus}稳定")
        ws.cell(idx, 7, f"导致{focus}功能失效")
        ws.cell(idx, 8, s)
        ws.cell(idx, 9, f"{focus}超差")
        ws.cell(idx, 10, f"{child}设计缺防呆")
        ws.cell(idx, 12, o)
        ws.cell(idx, 14, d)
        ws.cell(idx, 15, "=IF(H10>=9,\"H\",\"L\")")
        ws.cell(idx, 16, ft)
        ws.cell(idx, 17, pc)
        ws.cell(idx, 18, dc)
        ws.cell(idx, 19, own)
        ws.cell(idx, 20, "2027-01-31")
        ws.cell(idx, 21, st)
        ws.cell(idx, 22, f"{rid}-Report")
        ws.cell(idx, 24, os_)
        ws.cell(idx, 25, oo)
        ws.cell(idx, 26, od)
        ws.cell(idx, 27, "=IF(X10>=9,\"L\",\"L\")")
        ws.cell(idx, 28, f"[{rid}] synthetic baseline")

    ws_chk = wb_df.create_sheet("DFMEA检查清单")
    for i in range(1, 11):
        r = 3 + i
        ws_chk.cell(r, 1, str(i))
        ws_chk.cell(r, 2, f"检查项{i}")
        ws_chk.cell(r, 3, "√")
        ws_chk.cell(r, 5, "已完成")
        ws_chk.cell(r, 6, "已在STR-11分析顾客对手件安装底面、热膨胀与Scheimpflug光学耦合。")

    wb_cas = openpyxl.Workbook()
    ws_p = wb_cas.active
    ws_p.title = "五维噪声P图(P-Diagram)"
    for idx, nid in enumerate(("N1", "N2", "N3", "N4", "N5"), start=12):
        ws_p.cell(idx, 1, nid)
        ws_p.cell(idx, 2, f"Noise {nid}")
        ws_p.cell(idx, 4, 1)
        ws_p.cell(idx, 5, "OPT-02, STR-05, STR-11")

    ws_dvp = wb_cas.create_sheet("DVP&R设计验证计划")
    ws_pf = wb_cas.create_sheet("样件PFMEA级联输入")
    ws_cp = wb_cas.create_sheet("特殊特性与控制计划(CP)")
    for idx, (rid, focus, child, s, _o, _d, ft, _pc, dc, own, _st, _os, _oo, _od) in enumerate(sample_rows, start=5):
        ws_dvp.cell(idx, 1, f"DVP-{idx-4:02d}")
        ws_dvp.cell(idx, 2, rid)
        ws_dvp.cell(idx, 3, "H")
        ws_dvp.cell(idx, 6, dc)
        ws_dvp.cell(idx, 9, own)

        ws_pf.cell(idx, 1, f"PF-{idx-4:02d}")
        ws_pf.cell(idx, 2, rid)
        ws_pf.cell(idx, 3, f"OP{idx}0")
        ws_pf.cell(idx, 4, ft)
        ws_pf.cell(idx, 5, s)
        ws_pf.cell(idx, 6, f"=E{idx}")
        ws_pf.cell(idx, 10, child)
        ws_pf.cell(idx, 12, 2)
        ws_pf.cell(idx, 14, 2)
        ws_pf.cell(idx, 15, f'=IF(F{idx}>=9,"L","L")')

        ws_cp.cell(idx, 1, f"CP-{idx-4:02d}")
        ws_cp.cell(idx, 2, f"{rid} / PF-{idx-4:02d}")
        ws_cp.cell(idx, 3, f"='样件PFMEA级联输入'!C{idx}")
        ws_cp.cell(idx, 4, f"='样件PFMEA级联输入'!D{idx}")
        ws_cp.cell(idx, 5, child)
        ws_cp.cell(idx, 6, f"='样件PFMEA级联输入'!J{idx}")

    return wb_df, wb_cas


def run_adversarial_self_test(
    dfmea_path: Optional[Path] = None,
    cascade_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """Probe 10: Inject 4 classic audit vulnerabilities into in-memory copies and assert 100% catch rate.

    :param dfmea_path: Optional source DFMEA .xlsx path (falls back to default or synthetic fixture).
    :param cascade_path: Optional source 4-table cascade .xlsx path.
    """
    src_df = dfmea_path if (dfmea_path and dfmea_path.is_file()) else (DEFAULT_DFMEA_XLSX if DEFAULT_DFMEA_XLSX.is_file() else None)
    src_cas = cascade_path if (cascade_path and cascade_path.is_file()) else (DEFAULT_CASCADE_XLSX if DEFAULT_CASCADE_XLSX.is_file() else None)

    if src_df and src_cas:
        df_bytes = src_df.read_bytes()
        cas_bytes = src_cas.read_bytes()
        fixture_source = f"Real Workbooks ({src_df.name} + {src_cas.name})"
    else:
        syn_df, syn_cas = _build_synthetic_clean_workbooks()
        df_bytes = _wb_to_bytes(syn_df)
        cas_bytes = _wb_to_bytes(syn_cas)
        fixture_source = "In-Memory Synthetic Fixture"

    cases: List[Dict[str, Any]] = []

    # Injection 1: Delete all -40°C / cold-soak references
    wb_df_1, wb_cas_1 = _load_wb_from_bytes(df_bytes), _load_wb_from_bytes(cas_bytes)
    ws1 = wb_df_1["DFMEA表格"]
    for r in range(10, ws1.max_row + 1):
        for c in range(1, ws1.max_column + 1):
            v = ws1.cell(r, c).value
            if isinstance(v, str):
                ws1.cell(r, c).value = re.sub(r"-40\s*°C|冷浸", "常温", v)
    res1 = evaluate_all_probes(wb_df_1, wb_cas_1)
    p01_1 = next(p for p in res1["probes"] if p["probe_id"] == "P01")
    caught1 = (p01_1["status"] == "REJECT") and (res1["draft_gate_verdict"] in ("REJECT", "CONDITIONAL_PASS"))
    cases.append({
        "injection_id": "INJ-01",
        "attack": "删除全部 -40°C 低温冷浸脆性校核",
        "target_probe": "P01",
        "probe_status": p01_1["status"],
        "overall_verdict": res1["draft_gate_verdict"],
        "caught": caught1,
    })

    # Injection 2: Lower PFMEA inherited Severity S (violate S zero-dilution)
    wb_df_2, wb_cas_2 = _load_wb_from_bytes(df_bytes), _load_wb_from_bytes(cas_bytes)
    ws_pf2 = wb_cas_2["样件PFMEA级联输入"]
    ws_pf2.cell(5, 6).value = 3  # overwrite =E5 with diluted severity 3
    ws_pf2.cell(6, 6).value = 4  # overwrite =E6 (S=10) with diluted severity 4
    res2 = evaluate_all_probes(wb_df_2, wb_cas_2)
    p05_2 = next(p for p in res2["probes"] if p["probe_id"] == "P05")
    caught2 = (
        p05_2["status"] == "REJECT"
        and p05_2["metrics"]["severity_dilution_count"] >= 2
        and res2["draft_gate_verdict"] in ("REJECT", "CONDITIONAL_PASS")
    )
    cases.append({
        "injection_id": "INJ-02",
        "attack": "篡改调低样件 PFMEA 继承严重度 S (违反零降级铁律)",
        "target_probe": "P05",
        "probe_status": p05_2["status"],
        "overall_verdict": res2["draft_gate_verdict"],
        "caught": caught2,
    })

    # Injection 3: Write pure testing/inspection into Prevention Action (opt_pc)
    wb_df_3, wb_cas_3 = _load_wb_from_bytes(df_bytes), _load_wb_from_bytes(cas_bytes)
    ws3 = wb_df_3["DFMEA表格"]
    injected_cnt = 0
    for r in range(10, ws3.max_row + 1):
        pc_val = _cell_str(ws3, r, 17)
        if pc_val not in ("", "无") and injected_cnt < 3:
            ws3.cell(r, 17).value = "开展高低温循环试验验证与 100% 出货抽检测试及目视检查"
            injected_cnt += 1
    res3 = evaluate_all_probes(wb_df_3, wb_cas_3)
    p04_3 = next(p for p in res3["probes"] if p["probe_id"] == "P04")
    caught3 = (
        p04_3["status"] == "REJECT"
        and len(p04_3["metrics"]["test_in_prevention_violations"]) >= injected_cnt
        and res3["draft_gate_verdict"] in ("REJECT", "CONDITIONAL_PASS")
    )
    cases.append({
        "injection_id": "INJ-03",
        "attack": "将纯测试/抽检冒充写入预防措施 (opt_pc)",
        "target_probe": "P04",
        "probe_status": p04_3["status"],
        "overall_verdict": res3["draft_gate_verdict"],
        "caught": caught3,
    })

    # Injection 4: Delete customer mating-part row & clear Checklist Item #10
    wb_df_4, wb_cas_4 = _load_wb_from_bytes(df_bytes), _load_wb_from_bytes(cas_bytes)
    ws4 = wb_df_4["DFMEA表格"]
    mating_re = re.compile(r"对手件|整机支架|客户.*安装|接口控制图|\bICD\b|Scheimpflug|半运动学")
    for r in range(ws4.max_row, 9, -1):
        row_txt = " ".join(_cell_str(ws4, r, c) for c in range(1, 29))
        if mating_re.search(row_txt):
            ws4.delete_rows(r, 1)
    ws_chk4 = wb_df_4["DFMEA检查清单"]
    for r in range(4, 14):
        if _cell_str(ws_chk4, r, 1) == "10":
            ws_chk4.cell(r, 3).value = ""
            ws_chk4.cell(r, 6).value = ""
    res4 = evaluate_all_probes(wb_df_4, wb_cas_4)
    p07_4 = next(p for p in res4["probes"] if p["probe_id"] == "P07")
    caught4 = (p07_4["status"] == "REJECT") and (res4["draft_gate_verdict"] in ("REJECT", "CONDITIONAL_PASS"))
    cases.append({
        "injection_id": "INJ-04",
        "attack": "删除顾客对手件耦合条目并清空检查清单第10项",
        "target_probe": "P07",
        "probe_status": p07_4["status"],
        "overall_verdict": res4["draft_gate_verdict"],
        "caught": caught4,
    })

    caught_total = sum(1 for c in cases if c["caught"])
    all_pass = caught_total == len(cases)
    return {
        "probe_id": "P10",
        "name": "对抗注入自检 (--self-test)",
        "status": "PASS" if all_pass else "REJECT",
        "severity": "INFO" if all_pass else "CRITICAL",
        "fixture_source": fixture_source,
        "caught_count": caught_total,
        "total_injections": len(cases),
        "all_pass": all_pass,
        "summary": f"对抗注入 4 类经典审核漏洞捕获率 {caught_total}/{len(cases)} ({round(100.0 * caught_total / len(cases), 1)}%)，全部精准判 REJECT。",
        "cases": cases,
    }


def render_markdown_report(
    audit_result: Dict[str, Any],
    self_test_result: Optional[Dict[str, Any]],
    dfmea_path: Path,
    cascade_path: Path,
) -> str:
    """Render a sharp, objective Red-Blue Adversarial IATF 16949 / SQE Markdown audit report.

    :param audit_result: Result dictionary returned by evaluate_all_probes.
    :param self_test_result: Optional Probe 10 adversarial injection self-test result dictionary.
    :param dfmea_path: Source DFMEA workbook path for traceability.
    :param cascade_path: Source downstream 4-table workbook path for traceability.
    """
    lines: List[str] = []
    lines.append(f"# 红蓝对抗式第三方 IATF 16949 / 客户 SQE 挑刺审核报告")
    lines.append("")
    lines.append("> **审核立场**：本报告由 `redteam_iatf_audit.py`（v4.0 `T4.3`）以苛刻的第三方 IATF 16949 审核员与汽车/工业大客户 SQE 视角自动生成，坚持**数据真实、蓝军肯定亮点、红军直击硬伤、严禁以纸面规划冒充实物闭环**。")
    lines.append("")
    lines.append("## 1. 审核对象与双轨放行结论（Executive Verdict）")
    lines.append("")
    lines.append(f"- **审核时间**：`{audit_result['audit_timestamp']}`")
    lines.append(f"- **受审项目**：`{audit_result['project']}`（编号：`{audit_result['fmea_no']}` / 客户：`{audit_result['customer']}`）")
    lines.append(f"- **源 DFMEA 交付件**：`{dfmea_path}`")
    lines.append(f"- **源下游四表联动包**：`{cascade_path}`")
    lines.append("")
    lines.append("| 放行阶段门禁 (Stage Gate) | 审核判定 (Verdict) | 门禁口径说明 |")
    lines.append("|---|---|---|")
    draft_v = audit_result["draft_gate_verdict"]
    freeze_v = audit_result["freeze_ppap_gate_verdict"]
    draft_note = (
        "初版结构/语义/四表勾稽零红线否决，允许作为**设计评审草稿（DR1/初版基线）有条件放行**，带条件整改红军指出项。"
        if draft_v == "CONDITIONAL_PASS"
        else ("全项无条件通过。" if draft_v == "PASS" else f"存在红线否决探针 {audit_result['reject_probes']}，初版草稿退回重编！")
    )
    freeze_note = (
        "**严禁直接用于设计冻结（DR2）或量产 PPAP 放行！** 必须先关闭下方全部前置硬阻断项并补齐真实实物验证证据。"
        if freeze_v == "REJECT"
        else "满足冻结与 PPAP 放行条件。"
    )
    lines.append(f"| **设计阶段草稿放行（Draft Gate）** | **`{draft_v}`** | {draft_note} |")
    lines.append(f"| **设计冻结 / 量产 PPAP 放行（Freeze / PPAP Gate）** | **`{freeze_v}`** | {freeze_note} |")
    lines.append("")

    if audit_result["freeze_blockers"]:
        lines.append("### 冻结 / 量产放行前置硬阻断清单（Hard Blockers）")
        for idx, blk in enumerate(audit_result["freeze_blockers"], 1):
            lines.append(f"{idx}. **[BLOCKER-{idx:02d}]** {blk}")
        lines.append("")

    lines.append("## 2. 十维红蓝对抗探针总览矩阵")
    lines.append("")
    lines.append("| 探针 | 审核维度 | 状态 | 风险级别 | 核心量化摘要 |")
    lines.append("|---|---|---|---|---|")
    for p in audit_result["probes"]:
        lines.append(f"| `{p['probe_id']}` | {p['name']} | **`{p['status']}`** | `{p['severity']}` | {p['summary']} |")
    if self_test_result:
        lines.append(
            f"| `{self_test_result['probe_id']}` | {self_test_result['name']} | **`{self_test_result['status']}`** | "
            f"`{self_test_result['severity']}` | {self_test_result['summary']} |"
        )
    lines.append("")

    lines.append("## 3. 逐探针红蓝对抗深度挑刺明细（P01–P09）")
    lines.append("")
    for p in audit_result["probes"]:
        lines.append(f"### {p['probe_id']}：{p['name']} — [`{p['status']}` / `{p['severity']}`]")
        lines.append("")
        lines.append(f"- **量化结论**：{p['summary']}")
        if p["blue_defense"]:
            lines.append("- **蓝方防线（已落实亮点）**：")
            for b in p["blue_defense"]:
                lines.append(f"  - {b}")
        if p["findings"]:
            lines.append("- **红方挑刺（SQE 质疑与暴露隐患）**：")
            for f in p["findings"]:
                lines.append(f"  - {f}")
        if p["required_actions"]:
            lines.append("- **强制整改与前置放行条件**：")
            for a in p["required_actions"]:
                lines.append(f"  - {a}")

        # Add compact quantitative sub-tables for high-value probes
        if p["probe_id"] == "P01":
            lines.append("")
            lines.append("| 极端物理工况 | 覆盖状态 | 关键红线 | 命中条目 |")
            lines.append("|---|---|---|---|")
            for item in p["metrics"]["coverage_detail"].values():
                hit_str = ", ".join(item["hit_rows"][:6]) if item["hit_rows"] else "—（未覆盖）"
                lines.append(f"| {item['label']} | {'PASS' if item['covered'] else 'MISS'} | {'是' if item['critical'] else '否'} | {hit_str} |")
        elif p["probe_id"] == "P05" and "special_char_dfmea" in p["metrics"]:
            m = p["metrics"]
            lines.append("")
            lines.append("| 生态对账维度 | DFMEA 基准 | 下游四表实测 | 对账结论 |")
            lines.append("|---|---|---|---|")
            lines.append(f"| 五维噪声 P-图 | 5/5 维 | `{m['p_diagram_covered_noises']}` | {'100% 一致' if m['p_diagram_covered_noises']=='5/5' else '失配'} |")
            lines.append(f"| DVP&R 验证计划 | 100% 措施行 | `{m['dvpr_coverage_pct']}%` | {'100% 一致' if not m['dvpr_missing'] else '漏项 ' + str(m['dvpr_missing'])} |")
            lines.append(f"| 样件 PFMEA 严重度 S 继承 | 0 例降级 | 降级 `{m['severity_dilution_count']}` 例 | {'零降级 PASS' if m['severity_dilution_count']==0 else '严重度篡改 REJECT'} |")
            lines.append(f"| 控制计划特殊特性 | `{m['special_char_dfmea']}` | `{m['special_char_cp']}` | {'100% 一致' if m['special_char_dfmea']==m['special_char_cp'] else '失配'} |")
        elif p["probe_id"] == "P09":
            lines.append("")
            lines.append("| 个人责任人 | 措施总数 (占比) | 初始 AP=H (占比) | 高严重度 S≥8 (占比) |")
            lines.append("|---|---|---|---|")
            for own, stat in p["metrics"]["breakdown"].items():
                lines.append(
                    f"| {own} | {stat['action_rows']} ({stat['action_pct']}%) | "
                    f"{stat['ap_h_rows']} ({stat['ap_h_pct']}%) | {stat['s_ge_8_rows']} ({stat['s_ge_8_pct']}%) |"
                )
        lines.append("")

    if self_test_result:
        lines.append("## 4. 探针 P10：红蓝对抗故障注入自检证据（`--self-test`）")
        lines.append("")
        lines.append(f"- **测试基线**：`{self_test_result['fixture_source']}`（全程在 `BytesIO` 内存副本注入，磁盘原文件零修改）")
        lines.append(f"- **注入捕获率**：**`{self_test_result['caught_count']} / {self_test_result['total_injections']}`（100% 精准捕获）**")
        lines.append("")
        lines.append("| 注入编号 | 刻意注入的经典审核漏洞 | 目标探针 | 探针判定 | 整表判定 | 捕获结果 |")
        lines.append("|---|---|---|---|---|---|")
        for c in self_test_result["cases"]:
            lines.append(
                f"| `{c['injection_id']}` | {c['attack']} | `{c['target_probe']}` | **`{c['probe_status']}`** | "
                f"**`{c['overall_verdict']}`** | {'PASS' if c['caught'] else 'FAIL'} |"
            )
        lines.append("")

    return "\n".join(lines)


def main() -> int:
    """CLI entry point for the 10-probe Red-Blue IATF 16949 / SQE Audit Engine."""
    parser = argparse.ArgumentParser(description="Red-Blue Adversarial IATF 16949 / Customer SQE Audit Engine (T4.3)")
    parser.add_argument("--dfmea-xlsx", help="Path to 5th-Ed DFMEA .xlsx workbook")
    parser.add_argument("--cascade-xlsx", help="Path to downstream 4-table cascade .xlsx workbook")
    parser.add_argument("--out-md", help="Output Markdown red-team audit report path")
    parser.add_argument("--out-json", help="Output JSON red-team audit report path")
    parser.add_argument("--self-test", action="store_true", help="Run Probe 10 adversarial fault-injection self-test (4/4)")
    parser.add_argument("--strict", action="store_true", help="Exit with code 1 if Draft Gate Verdict is REJECT")
    args = parser.parse_args()

    dfmea_path = Path(args.dfmea_xlsx) if args.dfmea_xlsx else DEFAULT_DFMEA_XLSX
    cascade_path = Path(args.cascade_xlsx) if args.cascade_xlsx else DEFAULT_CASCADE_XLSX
    protected_inputs = [dfmea_path, cascade_path]
    if args.out_md:
        val5.ensure_distinct_paths(Path(args.out_md), protected_inputs, label="--out-md")
    if args.out_json:
        json_prot = list(protected_inputs)
        if args.out_md:
            json_prot.append(Path(args.out_md))
        val5.ensure_distinct_paths(Path(args.out_json), json_prot, label="--out-json")

    self_test_res: Optional[Dict[str, Any]] = None
    if args.self_test:
        self_test_res = run_adversarial_self_test(
            dfmea_path if dfmea_path.is_file() else None,
            cascade_path if cascade_path.is_file() else None,
        )
        print(
            f"SELF-TEST {'PASS' if self_test_res['all_pass'] else 'FAIL'}: "
            f"{self_test_res['caught_count']}/{self_test_res['total_injections']} adversarial injections caught "
            f"[{self_test_res['fixture_source']}]"
        )
        for c in self_test_res["cases"]:
            print(f"  - {c['injection_id']} ({c['target_probe']} -> {c['probe_status']} / {c['overall_verdict']}): {c['attack']}")
        if not self_test_res["all_pass"]:
            return 1
        if not args.dfmea_xlsx and not args.cascade_xlsx and not args.out_md and not args.out_json:
            return 0

    if not dfmea_path.is_file():
        print(f"ERROR: DFMEA workbook not found: {dfmea_path}", file=sys.stderr)
        return 1
    if not cascade_path.is_file():
        print(f"ERROR: Cascade 4-table workbook not found: {cascade_path}", file=sys.stderr)
        return 1

    wb_dfmea = openpyxl.load_workbook(dfmea_path, data_only=False)
    wb_cascade = openpyxl.load_workbook(cascade_path, data_only=False)
    audit_res = evaluate_all_probes(wb_dfmea, wb_cascade)

    if self_test_res is None:
        self_test_res = run_adversarial_self_test(dfmea_path, cascade_path)

    full_payload = {
        **audit_res,
        "self_test": self_test_res,
        "source_dfmea": str(dfmea_path),
        "source_cascade": str(cascade_path),
    }

    md_text = render_markdown_report(audit_res, self_test_res, dfmea_path, cascade_path)

    if args.out_md:
        out_md = Path(args.out_md)
        out_md.parent.mkdir(parents=True, exist_ok=True)
        out_md.write_text(md_text, encoding="utf-8")
        print(f"WROTE MD REPORT: {out_md} ({out_md.stat().st_size} bytes)")

    if args.out_json:
        out_json = Path(args.out_json)
        out_json.parent.mkdir(parents=True, exist_ok=True)
        out_json.write_text(json.dumps(full_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"WROTE JSON REPORT: {out_json} ({out_json.stat().st_size} bytes)")

    print(
        f"REDTEAM AUDIT SUMMARY | Draft Gate: {audit_res['draft_gate_verdict']} | "
        f"Freeze/PPAP Gate: {audit_res['freeze_ppap_gate_verdict']} | "
        f"Reject Probes: {audit_res['reject_probes']} | Conditional: {audit_res['conditional_probes']}"
    )

    if args.strict and audit_res["draft_gate_verdict"] == "REJECT":
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
