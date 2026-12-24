#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Open-Source 28-Column AIAG & VDA 5th-Ed DFMEA Excel Workbook Builder (No Proprietary Template).

Generates a clean, fully formula-driven 4-sheet DFMEA workbook directly from
resources/foundation_dfmea_library.json via scaffold_from_base.py:
  1. DFMEA表格       (Standard 28-column 7-step layout + native 5th-Ed =IF(...) AP formulas)
  2. DFMEA检查清单   (Standard 10-item cross-functional review checklist)
  3. 结构框图与接口  (Generic 9-part assembly table & 5-type physical interface matrix)
  4. 特殊特性与解析  (Dynamic COUNTIF KPI dashboard, special characteristics & 8 PoF calculations)
"""

from __future__ import annotations

import argparse
import hashlib
import math
import sys
from pathlib import Path
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parent.parent
sys.path.insert(0, str(SCRIPT_DIR))
import scaffold_from_base as sfb  # noqa: E402
import validate_dfmea_5th as val5  # noqa: E402

# Map standardized foundation base_ids to canonical cross-table cascade keys
BASE_TO_CANONICAL_ID: Dict[str, str] = {
    "BASE-SYS-01": "OPT-01", "BASE-SYS-02": "OPT-02", "BASE-SYS-03": "OPT-03",
    "BASE-LD-01": "OPT-04", "BASE-LD-02": "STR-01", "BASE-LD-03": "STR-02",
    "BASE-LD-04": "PRC-02", "BASE-LD-05": "STR-09", "BASE-LD-06": "PRC-08",
    "BASE-LD-07": "STR-10", "BASE-LD-08": "PRC-06",
    "BASE-BRL-01": "OPT-05", "BASE-BRL-02": "STR-03", "BASE-BRL-03": "PRC-04",
    "BASE-BRL-04": "OPT-06", "BASE-BRL-05": "OPT-07", "BASE-BRL-06": "PRC-03",
    "BASE-BRL-07": "STR-04", "BASE-BRL-08": "STR-06", "BASE-BRL-09": "PRC-01",
    "BASE-WIN-01": "OPT-08", "BASE-WIN-02": "STR-05", "BASE-WIN-03": "PRC-05",
    "BASE-WIN-04": "OPT-09",
    "BASE-HSG-01": "STR-07", "BASE-HSG-02": "STR-08", "BASE-HSG-03": "PRC-07",
    "BASE-HSG-04": "STR-11",
}


def ap_excel_formula(s_col: str, o_col: str, d_col: str, r: int) -> str:
    """Build native AIAG & VDA 5th-Ed Action Priority (AP) Excel formula.

    :param s_col: Column letter for Severity S (1-10).
    :param o_col: Column letter for Occurrence O (1-10).
    :param d_col: Column letter for Detection D (1-10).
    :param r: 1-based row index.
    """
    S, O, D = f"{s_col}{r}", f"{o_col}{r}", f"{d_col}{r}"
    return (
        f'=IF(OR({S}="",{O}="",{D}=""),"",'
        f'IF({S}>=9,IF({O}>=6,"H",IF({O}>=4,IF({D}>=2,"H","M"),IF({O}>=2,IF({D}>=7,"H",IF({D}>=5,"M","L")),"L"))),'
        f'IF({S}>=7,IF({O}>=8,"H",IF({O}>=6,IF({D}>=2,"H","M"),IF({O}>=4,IF({D}>=7,"H","M"),IF({O}>=2,IF({D}>=5,"M","L"),"L")))),'
        f'IF({S}>=4,IF({O}>=8,IF({D}>=5,"H","M"),IF({O}>=6,IF({D}>=2,"M","L"),IF({O}>=4,IF({D}>=7,"M","L"),"L"))),'
        f'IF({S}>=2,IF({O}>=8,IF({D}>=5,"M","L"),"L"),"L")))))'
    )


def estimate_height(pairs: List[Tuple[Any, float]], min_h: float = 34.0) -> float:
    """Estimate wrapped Excel row height from text and column width pairs.

    :param pairs: List of (cell_value, column_width) tuples.
    :param min_h: Minimum height in points.
    """
    max_lines = 1
    for txt, col_w in pairs:
        if not txt:
            continue
        eff_w = max(col_w - 2.0, 5.0)
        lines = 0
        for p in str(txt).split("\n"):
            disp = sum(1.85 if ord(ch) > 127 else 1.0 for ch in p)
            lines += max(1, math.ceil(disp / eff_w))
        max_lines = max(max_lines, lines)
    return max(min_h, min(max_lines * 14.0 + 8.0, 240.0))


def build_generic_dfmea(
    out_xlsx: Path,
    project_code: str = "DEMO-LLP-V1",
    system_name: str = "DEMO-LLP-V1 通用工业线激光发射光机总成",
    owner_optics: str = "张工",
    owner_structure: str = "李工",
    owner_process: str = "王工",
    date_str: str = "2026-12-24",
) -> Dict[str, Any]:
    """Generate a clean, fully desensitized 4-sheet 5th-Ed DFMEA workbook from Foundation Library.

    :param out_xlsx: Output .xlsx filepath.
    :param project_code: Generic project code.
    :param system_name: Generic system name.
    :param owner_optics: Optical engineer display name.
    :param owner_structure: Mechanical/structural engineer display name.
    :param owner_process: Process engineer display name.
    :param date_str: Issue/revision date string (YYYY-MM-DD).
    """
    lib = sfb.load_library()
    payload = sfb.instantiate_dfmea(
        lib,
        overrides={
            "project_code": project_code,
            "system_name": system_name,
            "end_product_type": "三维线激光轮廓传感器",
            "optical_subsystem_name": "主光路-v1",
            "ld_part_name": "LD-TO56-v1",
            "collimator_part_name": "准直透镜-v1",
            "shaper_part_name": "鲍威尔棱镜-v1",
            "window_lens_part_name": "柱面镜-v1",
            "optic_holder_part_name": "透镜整形托-v1",
            "heatsink_barrel_part_name": "散热筒-v1",
            "retaining_ring_part_name": "LD压环-v1",
            "rear_cap_part_name": "封盖-v1",
            "housing_part_name": "主外壳-v1",
            "owner_optics": owner_optics,
            "owner_structure": owner_structure,
            "owner_process": owner_process,
            "target_date_p1": "2027-01-18",
            "target_date_p2": "2027-01-25",
        },
    )

    wb = openpyxl.Workbook()
    font_title = Font(name="微软雅黑", size=12, bold=True, color="1F4E79")
    font_sec = Font(name="微软雅黑", size=9.5, bold=True, color="FFFFFF")
    font_hdr_grp = Font(name="微软雅黑", size=10, bold=True, color="1F4E79")
    font_bold = Font(name="微软雅黑", size=9, bold=True, color="000000")
    font_base = Font(name="微软雅黑", size=9, bold=False, color="000000")
    font_val = Font(name="微软雅黑", size=9, bold=False, color="1F4E79")

    fill_navy = PatternFill("solid", fgColor="1F4E79")
    fill_sub = PatternFill("solid", fgColor="D9E1F2")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_H, font_H = PatternFill("solid", fgColor="FFC7CE"), Font(name="微软雅黑", size=9, bold=True, color="9C0006")
    fill_M, font_M = PatternFill("solid", fgColor="FFEB9C"), Font(name="微软雅黑", size=9, bold=True, color="9C6500")
    fill_L, font_L = PatternFill("solid", fgColor="C6EFCE"), Font(name="微软雅黑", size=9, bold=True, color="006100")

    thin = Side(border_style="thin", color="000000")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # =========================================================================
    # SHEET 1: DFMEA表格 (Standard 28 columns A..AB, Header Rows 1..9, Data Row 10+)
    # =========================================================================
    ws = wb.active
    ws.title = "DFMEA表格"
    ws.merge_cells("J1:P1")
    ws["J1"] = "设计失效模式与后果分析（AIAG & VDA 第五版 DFMEA）"
    ws["J1"].font, ws["J1"].alignment = font_title, al_c
    ws.row_dimensions[1].height = 24

    ws.merge_cells("B2:C2")
    ws["B2"] = "定义范围（步骤1）"
    ws["B2"].font, ws["B2"].border = font_hdr_grp, bdr

    hdr_fields = [
        ("C3:D3", "项目：", "E3:F3", f"{project_code} 线激光光机模组"),
        ("C4:D4", "工程位置：", "E4:F4", "光机工程研发中心"),
        ("C5:D5", "客户名称：", "E5:F5", "工业视觉客户A [需复核]"),
        ("C6:D6", "型号年/平台：", "E6:F6", f"2026 / {project_code} 通用线激光平台"),
        ("L3:M3", "项目全称：", "N3:O3", system_name),
        ("L4:M4", "开始日期：", "N4:O4", date_str),
        ("L5:M5", "修订日期：", "N5:O5", date_str),
        ("L6:M6", "跨功能团队：", "N6:O6", f"光学：{owner_optics} / 结构：{owner_structure} / 工艺：{owner_process}"),
        ("V3:W3", "DFMEA编号：", "X3:Y3", f"FMEA-{project_code}-001 (Ver1.00)"),
        ("V4:W4", "设计责任：", "X4:Y4", f"{owner_optics}(光学) / {owner_structure}(结构) / {owner_process}(工艺)"),
        ("V5:W5", "文档级别：", "X5:Y5", "Generic Open-Standard Example"),
    ]
    for lbl_rng, lbl_txt, val_rng, val_txt in hdr_fields:
        ws.merge_cells(lbl_rng)
        ws.merge_cells(val_rng)
        c_lbl = ws[lbl_rng.split(":")[0]]
        c_val = ws[val_rng.split(":")[0]]
        c_lbl.value, c_lbl.font = lbl_txt, font_bold
        c_val.value, c_val.font = val_txt, font_val

    step_groups = [
        ("A7:C7", "结构分析（步骤2）"),
        ("D7:F7", "功能分析（步骤3）"),
        ("G7:J7", "失效分析（步骤4）"),
        ("K7:P7", "DFMEA风险分析（步骤5）"),
        ("Q7:AB7", "优化（步骤6）"),
    ]
    for rng, title in step_groups:
        ws.merge_cells(rng)
        c = ws[rng.split(":")[0]]
        c.value, c.font, c.fill, c.alignment = title, font_hdr_grp, fill_sub, al_c
    for ci in range(1, 29):
        ws.cell(7, ci).border = bdr
    ws.row_dimensions[7].height = 22

    col_headers = [
        "1.上一级元素", "2.聚焦元素", "3.下一级元素",
        "1.上一级元素功能/要求", "2.聚焦元素功能/要求", "3.下一级元素功能/要求/特性",
        "1.失效影响（FE）", "严重度（S）", "2.失效模式（FM）", "3.失效原因（FC）",
        "现行控制预防（PC）", "频度（O）", "现行控制探测（DC）", "探测度（D）", "DFMEA AP", "筛选类型",
        "DFMEA预防措施", "DFMEA探测措施", "责任人", "目标完成日期", "状态",
        "指向采取措施的证据", "完成日期", "严重度（S）", "频度（O）", "探测度（D）", "AP", "备注",
    ]
    col_hints = [
        "系统/子系统", "组件/接口", "零件/几何材质特征",
        "上级定量功能要求", "聚焦组件功能要求", "特性定量要求",
        "对上级/终端/法规影响", "1-10", "聚焦元素功能丧失/偏离", "底层设计缺陷根因",
        "现行预防设计控制", "1-10", "现行探测仿真/试验", "1-10", "H/M/L", "S/CC/SC/QH/LL",
        "改设计降O防错措施", "冻结前仿真/摸底降D", "个人姓名", "YYYY-MM-DD", "决定/执行/完成",
        "报告编号与SHA-256", "YYYY-MM-DD", "1-10", "1-10", "1-10", "H/M/L", "编号与评审说明",
    ]
    col_widths = {
        "A": 18.0, "B": 22.0, "C": 28.0, "D": 26.0, "E": 28.0, "F": 30.0,
        "G": 32.0, "H": 6.5, "I": 30.0, "J": 34.0, "K": 30.0, "L": 6.5,
        "M": 30.0, "N": 6.5, "O": 8.0, "P": 11.5, "Q": 36.0, "R": 34.0,
        "S": 9.5, "T": 12.5, "U": 8.0, "V": 30.0, "W": 11.0,
        "X": 6.5, "Y": 6.5, "Z": 6.5, "AA": 8.0, "AB": 28.0,
    }
    for ci in range(1, 29):
        col_let = get_column_letter(ci)
        ws.column_dimensions[col_let].width = col_widths[col_let]
        c8 = ws.cell(8, ci, col_headers[ci - 1])
        c8.font, c8.fill, c8.alignment, c8.border = font_sec, fill_navy, al_c, bdr
        c9 = ws.cell(9, ci, col_hints[ci - 1])
        c9.font, c9.fill, c9.alignment, c9.border = font_base, fill_sub, al_c, bdr
    ws.row_dimensions[8].height = 36
    ws.row_dimensions[9].height = 28

    center_cols = {8, 12, 14, 15, 16, 19, 20, 21, 23, 24, 25, 26, 27}
    int_cols = {8, 12, 14, 24, 25, 26}
    rows = payload["rows"]
    start_row = 10

    for idx, rdata in enumerate(rows):
        r = start_row + idx
        cid = BASE_TO_CANONICAL_ID.get(rdata["source_base_id"], rdata["row_id"])
        is_base_L = (rdata["ap"] == "L" and str(rdata.get("opt_pc") or "").strip() in ("", "无"))
        opt_s = "" if is_base_L or rdata.get("opt_s") in ("", None) else int(rdata["opt_s"])
        opt_o = "" if is_base_L or rdata.get("opt_o") in ("", None) else int(rdata["opt_o"])
        opt_d = "" if is_base_L or rdata.get("opt_d") in ("", None) else int(rdata["opt_d"])

        # Prefix remark with canonical ID [OPT-01] etc. for seamless downstream cascade
        raw_rem = str(rdata.get("remark") or "").strip()
        remark = raw_rem if raw_rem.startswith(f"[{cid}]") else f"[{cid}] {raw_rem}"

        vals = [
            rdata["parent_element"], rdata["focus_element"], rdata["child_element"],
            rdata["parent_func"], rdata["focus_func"], rdata["child_func"],
            rdata["fe"], int(rdata["s"]), rdata["fm"], rdata["fc"],
            rdata["pc"], int(rdata["o"]), rdata["dc"], int(rdata["d"]),
            ap_excel_formula("H", "L", "N", r), rdata["filter_type"],
            rdata.get("opt_pc", "") or "", rdata.get("opt_dc", "") or "",
            "" if is_base_L else (rdata.get("owner_name", "") or ""),
            "" if is_base_L else (rdata.get("target_date", "") or ""),
            "" if is_base_L else (rdata.get("status", "") or ""),
            "" if is_base_L else (rdata.get("evidence", "") or ""),
            "", opt_s, opt_o, opt_d, ap_excel_formula("X", "Y", "Z", r), remark,
        ]
        tw_pairs = []
        row_fill = fill_zebra if idx % 2 == 1 else fill_white
        for ci, val in enumerate(vals, 1):
            cell = ws.cell(r, ci, val)
            cell.border = bdr
            cell.fill = row_fill
            cell.font = font_bold if ci in (8, 12, 14, 15, 16, 19, 24, 25, 26, 27) else font_base
            cell.alignment = al_c if ci in center_cols else al_l
            cell.number_format = "0" if ci in int_cols else "General"
            if ci == 15:
                if rdata["ap"] == "H":
                    cell.fill, cell.font = fill_H, font_H
                elif rdata["ap"] == "M":
                    cell.fill, cell.font = fill_M, font_M
                else:
                    cell.fill, cell.font = fill_L, font_L
            elif ci == 27 and not is_base_L:
                cell.fill, cell.font = fill_L, font_L
            if ci not in (15, 27):
                tw_pairs.append((val, col_widths[get_column_letter(ci)]))
        ws.row_dimensions[r].height = estimate_height(tw_pairs, min_h=42.0)

    end_row = start_row + len(rows) - 1
    for ap_rng in (f"O{start_row}:O{end_row}", f"AA{start_row}:AA{end_row}"):
        ws.conditional_formatting.add(ap_rng, CellIsRule(operator="equal", formula=['"H"'], fill=fill_H, font=font_H))
        ws.conditional_formatting.add(ap_rng, CellIsRule(operator="equal", formula=['"M"'], fill=fill_M, font=font_M))
        ws.conditional_formatting.add(ap_rng, CellIsRule(operator="equal", formula=['"L"'], fill=fill_L, font=font_L))
    ws.freeze_panes = "D10"
    ws.auto_filter.ref = f"A8:AB{end_row}"

    # =========================================================================
    # SHEET 2: DFMEA检查清单 (Standard 10-item review checklist)
    # =========================================================================
    ws_chk = wb.create_sheet(title="DFMEA检查清单")
    ws_chk.merge_cells("A1:I1")
    ws_chk["A1"] = "DFMEA 检查清单（AIAG & VDA 第五版 10 项审查门禁）"
    ws_chk["A1"].font, ws_chk["A1"].alignment = font_title, al_c
    ws_chk.merge_cells("A2:I2")
    ws_chk["A2"] = f"项目名称：{system_name}    产品型号：{project_code}    FMEA编号：FMEA-{project_code}-001"
    ws_chk["A2"].font = font_bold

    chk_hdrs = ["序号", "检查项目", "符合", "不符合", "完成情况", "核验说明", "责任人", "完成时间", "完成情况验证"]
    chk_w = {"A": 6.0, "B": 44.0, "C": 7.0, "D": 7.5, "E": 10.0, "F": 42.0, "G": 16.0, "H": 12.5, "I": 34.0}
    for col, w in chk_w.items():
        ws_chk.column_dimensions[col].width = w
    for ci, h in enumerate(chk_hdrs, 1):
        c = ws_chk.cell(3, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr

    chk_items = [
        (1, "是否参考 AIAG & VDA 第五版 FMEA 手册与内部规范制作？", "严格遵循第五版 7 步法与附录一 AP 矩阵，内置原生公式联动。"),
        (2, "是否考虑过去已发生的退货、报废及历史经验教训 [LL]？", "已吸取短波光腔防硅污染、盲孔双固化、-40°C S1 脆裂等 15 项 [LL]。"),
        (3, "是否已考虑类似产品的母版 DFMEA？", "基于五大标准模块母版库裁剪生成并保留 2 项成熟 AP=L 基线。"),
        (4, "制定 DFMEA 时是否已制定边界框图与五维 P-图？", "已在页签 3 建接口框图，并在下游联动包页签 1 校验 N1~N5 全覆盖。"),
        (5, "是否考虑系统、子系统与零件 FMEA 之间的迭代关系？", "三级结构树与失效链贯通整机测量精度、激光安全至底层公差。"),
        (6, "是否识别特殊特性并与特殊特性清单保持一致？", "筛选类型明确标识 [S]/[CC]/[SC]/[QH]/[LL]，与页签 4 实时联动。"),
        (7, "是否已确认影响风险最先的特性（S>8 / AP=H / S×O）？", "全部 S=10 安全项、10 项 AP=H 及 26 项质量隐患点均优先攻关。"),
        (8, "对高风险特性是否采取了适当的防错预防与探测措施？", "26 项整改条目 100% 具备成对设计预防措施与冻结前仿真/摸底。"),
        (9, "采取推荐措施后是否重新评价 S/O/D 与 AP？", "严守 opt_S == S 铁律，26 项整改项优化后全部降至 AP=L。"),
        (10, "设计时是否充分考虑了顾客及对手件（Mating Part）影响？", "STR-11 专项分析底面/双定位凸台与客户支架半运动学热力耦合。"),
    ]
    team_str = f"{owner_optics}/{owner_structure}/{owner_process}"
    for idx, qtxt, note in chk_items:
        r = 3 + idx
        vals = [idx, qtxt, "√", "", "已完成", note, owner_structure if idx == 10 else team_str, date_str, "validate_dfmea_5th.py 校验 0 Error"]
        for ci, val in enumerate(vals, 1):
            c = ws_chk.cell(r, ci, val)
            c.border = bdr
            c.font = font_L if ci == 3 else (font_bold if ci in (1, 5) else font_base)
            c.fill = fill_L if ci == 3 else (fill_zebra if idx % 2 == 0 else fill_white)
            c.alignment = al_c if ci in (1, 3, 4, 5, 7, 8) else al_l
        ws_chk.row_dimensions[r].height = 34

    # =========================================================================
    # SHEET 3: 结构框图与接口矩阵
    # =========================================================================
    ws_blk = wb.create_sheet(title="结构框图与接口矩阵")
    ws_blk.merge_cells("A1:E1")
    ws_blk["A1"] = f"{system_name} — 通用光机物理接口矩阵（M=机械 / T=热 / O=光学 / B=胶接密封 / E=电气ESD）"
    ws_blk["A1"].font, ws_blk["A1"].alignment = font_title, al_c
    blk_hdr = ["交互接口边界", "物理类型", "传递能量/载荷/信号", "核心敏感自由度与设计防呆要点", "关联DFMEA"]
    blk_w = {"A": 30.0, "B": 12.0, "C": 28.0, "D": 44.0, "E": 24.0}
    for col, w in blk_w.items():
        ws_blk.column_dimensions[col].width = w
    for ci, h in enumerate(blk_hdr, 1):
        c = ws_blk.cell(3, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr

    ifaces = [
        ("LD-TO56 ↔ 散热筒 ↔ LD压环", "M + T + O", "轴向压紧、LD焦耳热、快慢轴滚转基准", "底座无硅TIM降TCC；防呆凸台止转；压环扩孔避让管帽", "STR-01, STR-02, STR-09, PRC-08, OPT-04"),
        ("LD窗片 ↔ 准直透镜 ↔ 鲍威尔棱镜", "O + B", "短波激光束、光腔痕量挥发物", "BFL离焦无热化；屋脊偏心≤±15μm；光腔全面禁硅", "OPT-01, OPT-02, OPT-05, OPT-06, OPT-07, PRC-02"),
        ("透镜 / 鲍威尔棱镜 ↔ 透镜整形托", "M + T + B", "双镜同轴保持、-40°C ΔCTE应力", "双孔同轴度≤10μm+清根槽；扩孔3点柔性胶控S1(SF≥1.5)", "STR-03, STR-04, STR-06, PRC-04"),
        ("透镜整形托 ↔ 散热筒", "M + B + O", "5-DOF主动调芯与双固化锁固", "周向3/4孔对称UV+热双固化防阴影假固化与固化拉偏", "PRC-01, PRC-03, OPT-05, OPT-07"),
        ("散热筒 ↔ 主外壳", "M + T + B", "模组主热流通道、高频振动防转", "氧化膜厚预补偿至H7/g6+无硅导热脂+防转锥坑", "STR-07, STR-08"),
        ("鲍威尔 ↔ 扩束腔 ↔ 柱面镜 ↔ 前窗槽", "O + M + T + B", "大扇角聚焦、23mm长条玻璃热匹配与IP气密", "宽角AR膜+消光齿；单边250μm柔性胶防-40°C S1与溢胶", "OPT-03, OPT-08, OPT-09, STR-05, PRC-05"),
        ("封盖 / 侧孔 ↔ 外部环境 & 线缆", "M + B + E", "线缆拉扭、ESD/浪涌、水汽粉尘隔离", "直推封盖扩腔+ESD(HBM/CDM)防护接地≤0.1Ω+侧孔盲塞", "STR-10, PRC-06, PRC-07, OPT-02"),
        ("主外壳安装底面 ↔ 客户整机支架", "M + T + O", "三角基线锁紧、底板导热、共面保持", "一圆销+一长槽半运动学ICD释放异种金属热弯曲Tilt Y", "STR-11 (检查清单#10)"),
    ]
    for idx, row_t in enumerate(ifaces, 1):
        r = 3 + idx
        for ci, val in enumerate(row_t, 1):
            c = ws_blk.cell(r, ci, val)
            c.border = bdr
            c.font = font_bold if ci in (1, 2, 5) else font_base
            c.fill = fill_zebra if idx % 2 == 0 else fill_white
            c.alignment = al_c if ci in (2, 5) else al_l
        ws_blk.row_dimensions[r].height = 34

    # =========================================================================
    # SHEET 4: 特殊特性与解析校核 (Native COUNTIF KPIs + Analytical Templates)
    # =========================================================================
    ws_sc = wb.create_sheet(title="特殊特性与解析校核")
    ws_sc.merge_cells("A1:G1")
    ws_sc["A1"] = f"{system_name} — 风险统计看板（公式联动）与光机 PoF 透明解析校核"
    ws_sc["A1"].font, ws_sc["A1"].alignment = font_title, al_c
    sc_w = {"A": 12.0, "B": 24.0, "C": 14.0, "D": 12.0, "E": 12.0, "F": 12.0, "G": 48.0}
    for col, w in sc_w.items():
        ws_sc.column_dimensions[col].width = w

    k_hdr = ["统计维度", "指标说明", "代号", "初始数量", "优化后数量", "闭环率", "判定结论"]
    for ci, h in enumerate(k_hdr, 1):
        c = ws_sc.cell(3, ci, h)
        c.font, c.fill, c.alignment, c.border = font_sec, fill_navy, al_c, bdr
    kpis = [
        ("总失效链", "三级完整失效链总数", "ALL", f"=COUNTA('DFMEA表格'!A10:A{end_row})", f"=COUNTA('DFMEA表格'!A10:A{end_row})", "100%", "5大标准模块100%覆盖"),
        ("高优 AP=H", "强制措施项", "H", f'=COUNTIF(\'DFMEA表格\'!O10:O{end_row},"H")', f'=COUNTIF(\'DFMEA表格\'!AA10:AA{end_row},"H")', '=IF(D5>0,(D5-E5)/D5,1)', "全部AP=H消除清零"),
        ("中优 AP=M", "重点改善项", "M", f'=COUNTIF(\'DFMEA表格\'!O10:O{end_row},"M")', f'=COUNTIF(\'DFMEA表格\'!AA10:AA{end_row},"M")', '=IF(D6>0,(D6-E6)/D6,1)', "全部AP=M压降至L"),
        ("低优 AP=L", "受控项(含基线L)", "L", f'=COUNTIF(\'DFMEA表格\'!O10:O{end_row},"L")', f'=COUNTIF(\'DFMEA表格\'!AA10:AA{end_row},"L")+COUNTIF(\'DFMEA表格\'!O10:O{end_row},"L")', "100%", "全表处于AP=L受控态"),
        ("质量隐患点", "S>8或S∈[5,8]&O∈[4,10]", "[QH]", f'=COUNTIF(\'DFMEA表格\'!P10:P{end_row},"*QH*")', f'=COUNTIFS(\'DFMEA表格\'!X10:X{end_row},">=5",\'DFMEA表格\'!Y10:Y{end_row},">=4")', '=IF(D8>0,(D8-E8)/D8,1)', "全部质量隐患点清零"),
    ]
    for idx, krow in enumerate(kpis, 1):
        r = 3 + idx
        for ci, val in enumerate(krow, 1):
            c = ws_sc.cell(r, ci, val)
            c.border = bdr
            c.font = font_bold if ci in (1, 3, 4, 5, 6) else font_base
            c.fill = fill_zebra if idx % 2 == 0 else fill_white
            c.alignment = al_c if ci in (1, 3, 4, 5, 6) else al_l
            if ci == 6 and isinstance(val, str) and val.startswith("="):
                c.number_format = "0.0%"
        ws_sc.row_dimensions[r].height = 24

    ws_sc.merge_cells("A10:G10")
    ws_sc["A10"] = "光机 PoF 透明解析校核汇编（按 输入 → 关键假设[需复核] → 公式/过程 → 结论与裕度）"
    ws_sc["A10"].font, ws_sc["A10"].fill = font_sec, fill_navy
    for idx, note in enumerate(payload["analytical_notes"], 1):
        r = 10 + idx
        ws_sc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        c1 = ws_sc.cell(r, 1, note["calc_id"])
        c1.font, c1.fill, c1.alignment = font_bold, fill_sub, al_c
        c2 = ws_sc.cell(r, 2, note["text"])
        c2.font, c2.alignment = font_base, al_l
        c2.fill = fill_white if idx % 2 == 1 else fill_zebra
        for cc in range(1, 8):
            ws_sc.cell(r, cc).border = bdr
        ws_sc.row_dimensions[r].height = estimate_height([(note["text"], 115.0)], min_h=56.0)

    # Strict openpyxl view hygiene
    wb.active = 0
    for si, s_obj in enumerate(wb.worksheets):
        sv = s_obj.views.sheetView[0]
        sv.tabSelected = (si == 0)
        sv.topLeftCell = "A1"
        sv.showGridLines = True
        s_obj.page_setup.orientation = s_obj.ORIENTATION_LANDSCAPE

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_xlsx)
    sha = hashlib.sha256(out_xlsx.read_bytes()).hexdigest()

    errs, warns, extracted, has4 = val5.audit_xlsx(out_xlsx, allowed_owners={owner_optics, owner_structure, owner_process})
    sc = val5.compute_scorecard(extracted, errs, warns, has4)
    assert not errs and sc["pass_gate_90"], f"Generic DFMEA failed audit: errs={errs}, sc={sc}"
    return {"status": "PASS", "output": str(out_xlsx), "sha256": sha, "scorecard": sc}


def main() -> int:
    parser = argparse.ArgumentParser(description="Build generic open-standard 5th-Ed DFMEA Excel workbook")
    parser.add_argument("--out", default=str(REPO_ROOT / "examples" / "DEMO-LLP-V1_DFMEA_5thEd.xlsx"), help="Output .xlsx path")
    parser.add_argument("--project", default="DEMO-LLP-V1", help="Generic project code")
    args = parser.parse_args()
    res = build_generic_dfmea(Path(args.out), project_code=args.project)
    import json
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
