#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""3D STEP + 2D Engineering Drawing (ISO 10110 / GB/T 1182) Automated Reconciliation Engine.

Parses controlled optical, mechanical, material, and environmental annotations from 2D
engineering drawing OCR/text/PDF/JSON inputs, reconciles them against a 5th-Ed DFMEA
Excel workbook (read-only) and a step-document-reader ``report.json`` (read-only),
flags 3D-vs-2D geometry lag conflicts, and outputs structured JSON + Markdown reports.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


REPO_ROOT = Path(__file__).resolve().parent.parent.parent
DEFAULT_DFMEA_XLSX = REPO_ROOT / "examples" / "DEMO-LLP-V1_DFMEA_5thEd.xlsx"
DEFAULT_STEP_REPORT = REPO_ROOT / "examples" / "DEMO-LLP-V1_step_report.json"
DEFAULT_SELFTEST_JSON = Path(tempfile.gettempdir()) / "optomech_fmea_reconcile_2d_selftest.json"
DEFAULT_SELFTEST_MD = Path(tempfile.gettempdir()) / "optomech_fmea_reconcile_2d_selftest.md"

REVIEW_TAG_PATTERN = re.compile(r"\[[^\]]*复核[^\]]*\]")

COL_NAMES: Dict[int, str] = {
    1: "A_上一级元素",
    2: "B_聚焦元素",
    3: "C_下一级元素",
    4: "D_上一级功能",
    5: "E_聚焦元素功能",
    6: "F_下一级功能特性",
    7: "G_失效影响FE",
    9: "I_失效模式FM",
    10: "J_失效起因FC",
    11: "K_现行预防PC",
    13: "M_现行探测DC",
    16: "P_筛选类型",
    17: "Q_优化预防措施",
    18: "R_优化探测措施",
    22: "V_证据",
    28: "AB_备注",
}

PART_ALIAS_RULES: List[Tuple[str, Tuple[str, ...]]] = [
    ("透镜整形托-v1", ("透镜鲍威尔托", "双镜同轴镜托", "同轴镜托", "镜托")),
    ("LD压环-v1", ("LD压环", "螺纹压环", "压环")),
    ("散热筒-v1", ("散热筒", "核心热沉", "热沉筒", "LD安装座")),
    ("主外壳-v1", ("主外壳-v1", "主结构壳体", "主外壳", "外壳前端", "外壳侧壁", "外壳")),
    ("封盖-v1", ("封盖", "尾部密封出线盖", "尾盖")),
    ("柱面镜-v1", ("柱面镜", "出光窗口镜", "窗口镜")),
    ("鲍威尔棱镜-v1", ("鲍威尔棱镜", "鲍威尔")),
    ("准直透镜-v1", ("准直透镜", "准直透镜-v1")),
    ("LD-TO56-v1", ("TO-56", "半导体激光器", "LD-v2")),
]


SAMPLE_DEMO_LLP_V1_DRAWING_SPEC_TEXT = """\
# DEMO-LLP-V1 线激光发射模组 2D受控工程图与光学规格书汇总 (Rev B / ECN-2026-04)

## 1. 整机光机与环境规格书 (SPEC-DEMO-LLP-V3-001)
- 激光工作波长：405 nm / 450 nm（短波单模 LD，波长温漂系数 dλ/dT = +0.065 nm/°C）
- 激光辐射安全等级：Class 2M（符合 GB 7247.1 / IEC 60825-1；100 mm 处 φ7.0 mm 孔径内局部热点峰均比 ≤ 1.30）
- 工作温区：-20~+60°C；存储温区：-40~+85°C；外壳自然散热允许温升 ΔT ≤ 20 K，散热筒-外壳温差 ≤ 1.5 K
- 外壳防护等级：IP67（对标 GB/T 4208 / IEC 60529，含 IP6X 负压滑石粉防尘 8 h 及等效压差气密检漏，耐受 ±30~50 kPa 呼吸压差）
- 线宽与热稳定性：工作距离处 Z 向束腰线宽 FWHM = 50~80 μm；全温区等效轴向热离焦 |Despace X| ≤ ±4.0 μm，线宽热漂移率 ≤ 15%
- 光线均匀性与直线度：平顶均匀度 ≥ 80%（涟漪 ≤ ±10%），左右半视场照度不对称度 ≤ 10%（出厂终检红线 ≤ 8%），直线度 Smile/Bow ≤ ±25.0 μm
- 杂散光抑制：工作距离处伴生副线/鬼影峰值照度相对主线 ≤ -30 dB（≤ 0.1%）
- 机械环境可靠性：随机/正弦振动 10~500 Hz，机械冲击 50G；振动后 Roll θ_X ≤ 0.10 mrad（20.6″），轴向滑移 Despace X ≤ 2.0 μm
- 寿命与光腔洁净度：额定工作寿命 ≥ 10000 h（功率衰减 ≤ 10%），单界面透过率衰减 ≤ 0.5%；+60°C 满功率 500 h 加速光化学摸底；光腔颗粒洁净度 ≤ 5.0 μm
- 电气绝缘与拉拔：尾腔引脚对壳绝缘电阻 ≥ 100 MΩ @ DC 100V；外部线缆轴向静拉力 ≥ 20 N（保持 1 min），引脚扭转角限值 ≤ 50.0 mrad（10313.2″）
- 整机对手件热弯曲指标：开机预热及 ΔT = ±20 K 工况下，出射激光面俯仰热弯曲 Tilt Y ≤ 0.05 mrad（10.3″）、偏摆 Tilt Z ≤ 0.08 mrad（16.5″）

## 2. 光学零件 2D 受控图（ISO 10110 标注）

### 零件：准直透镜 (准直透镜-v1)
- 玻璃材料：H-K9L（模压非球面，兼选无热化负 dn/dT 磷酸盐玻璃 H-FK61 备选；α = 7.1×10^-6 /K）
- 外形与面形：外径 φ6.00 -0.015/-0.030 mm，中心厚 2.80±0.03 mm，有效焦距 EFL = 4.149±0.041 mm（±1.0% @n=1.760），浅弧面朝 LD、强凸面朝鲍威尔棱镜
- 防装反结构：非有效通光外缘（>φ5.40 mm）单侧设宽度 0.35 mm 平面法兰台面
- ISO 10110 光学公差：0/ 1(0.25) 面形 PV ≤ λ/4（热挤压后 PV ≤ λ/6）；1/ 3×0.04 表面疵病；2/ 10 nm/cm 应力双折射；3/ RMS ≤ 0.05λ 波前畸变（准直残余发散角 ≤ ±0.50 mrad / ±103.1″，反向错装发散角超差阈值 > 5.0 mrad / Despace X > 300 μm）；4/ 2×0.10 气泡杂质；5/ 0.5′ 中心偏与倾斜（光轴中心偏 ≤ ±5.0 μm）
- 宽角 AR 镀膜：405 nm / 450 nm 增透膜，AOI=0° 时 R ≤ 0.25%，AOI=45° 时 R_avg ≤ 0.5%

### 零件：鲍威尔棱镜 (鲍威尔棱镜-v1)
- 玻璃材料：N-BK7（高均匀退火光学玻璃；α = 7.1×10^-6 /K）
- 外形尺寸：外径 φ6.00 -0.015/-0.030 mm，长度 5.50±0.05 mm
- 屋脊非球面公差：圆锥常数 K 与顶点曲率半径 R_apex 公差 ≤ ±2.0%，屋脊局部斜率误差 Slope Error ≤ ±0.35 mrad（±72″，采样窗口 ≤ 50 μm）；屋脊受压斜率畸变 ≤ 0.10 mrad（20.6″），冷浸后均匀度变化 ≤ 3%
- ISO 10110 光学公差：0/ 1(0.25) 面形；1/ 3×0.04 表面疵病；2/ 10 nm/cm 应力双折射；3/ 0.07λ 波前畸变；4/ 2×0.10 气泡杂质；5/ 0.5 mrad 中心偏与倾斜（屋脊相对 φ6.00 外圆中心偏 ≤ ±5.0 μm，入射偏心预算 |Decenter| ≤ ±15.0 μm，倾角 |Tilt| ≤ ±2.8 mrad / ±578″，受压偏折阈值 ≤ 0.20 mrad / 41.3″）
- 宽角 AR 镀膜：0°~48° 宽入射角增透膜，AOI=0° 时 R ≤ 0.25%，AOI=45° 时 R_avg ≤ 0.5%
- 滚转共面公差：鲍威尔扇形面与柱面镜母线及外壳 Z=0 底面滚转失配 |Roll θ_X| ≤ 1.50 mrad（309.4″）

### 零件：柱面镜 (柱面镜-v1)
- 玻璃材料：H-K9L（可选 N-BK7 等效牌号）
- 外形尺寸：23.00(-0.02/-0.05) × 4.00(-0.02/-0.05) × 5.00±0.05 mm，柱面曲率半径 R = 17.80±0.09 mm（±0.5%），直径 φ35.60 mm
- ISO 10110 光学公差：0/ 1 N 局部光圈面形；1/ 3×0.06 表面疵病；2/ 10 nm/cm 应力双折射；3/ RMS ≤ 0.07λ 波前畸变；4/ 2×0.10 气泡杂质；5/ 0.5 mrad 中心偏与倾斜（前后楔角 ≤ 0.5 mrad / 103″，母线相对底面平行度 ≤ 0.8 mrad / 165″）
- 装配姿态与热弯曲预算：综合俯仰倾角 |Tilt Y/Z| ≤ ±1.5 mrad（±309″），高度偏心 |Decenter Z| ≤ ±30.0 μm；粘接溢胶遮光限值 ≤ 0.20 mm，粘接倾角漂移限值 ≤ 0.50 mrad（103.1″），低温柱面弯曲 Tilt Z ≤ 0.10 mrad（20.6″）
- 宽角 AR 镀膜：0°~48° 宽入射角增透膜，AOI=0° 时 R ≤ 0.25%，AOI=45° 时 R_avg ≤ 0.5%

### 零件：半导体激光器 (TO-56 LD-TO56-v1)
- 光电规格：405 nm / 450 nm TEM00 单横模，电热耗散功率 0.5~1.5 W，管壳温度限值 T_case ≤ 55°C（结温裕度 ≥ 15 K）
- 发散角与分档：快轴 FWHM 22°±2°、慢轴 8°±1.5°（默认目录品 ±15%~±25%，定制分档 Binning 1/e² 波动 ≤ ±7%，准直光斑波动 ≤ ±8%）
- 贴装与封装：有源区相对 φ5.60 mm 底座贴装偏心 ≤ ±30.0 μm，像散 ≤ 5.0 μm；管帽窗口通光孔升级为 φ1.80 mm（原 φ1.20 mm）；LD 方位滚转对准公差 ≤ ±8.73 mrad（±1800″）

## 3. 机械零件 2D 受控图（GB/T 1182 & GB/T 1800 标注）

### 零件：透镜整形托-v1
- 材料与表面处理：Al 6061-T6（α = 23.0×10^-6 /K），黑色阳极氧化，氧化膜厚 8~14 μm（ε ≥ 0.85）
- 关键配合尺寸（ECN 扩孔）：双端光学安装内孔 φ6.06 H7（原 STEP 为 φ6.00 mm，单边预留 0.030 mm 容胶及低温缓冲间隙），外径 φ8.00 -0.01/-0.03 mm
- 形位公差（GB/T 1182）：双端 φ6.06 H7 内孔同轴度 ≤ 0.010 mm，基准台阶端面垂直度 ≤ 0.010 mm，端面跳动 ≤ 0.010 mm；表面粗糙度 Ra 0.8
- 调芯锁固预算：固化后镜托横向拉偏 |Decenter Y/Z| ≤ 3.0~5.0 μm，倾角漂移 |Tilt Y/Z| ≤ 0.30 mrad（61.9″），低温倾角漂移 Tilt ≤ 0.15 mrad（30.9″）；双镜固有定心偏差预算 ≤ ±15.0 μm

### 零件：LD压环-v1
- 材料与表面处理：Al 6061-T6，本色硬质阳极氧化，氧化膜厚 8~14 μm
- 关键配合尺寸（ECN 扩孔防干涉）：中心避让通孔 φ4.70 +0.10/0 mm（原 STEP 仅 φ3.50 mm，避让 TO-56 φ3.55/4.40 mm 管帽），外螺纹 M8×0.5（配合散热筒 φ7.45 mm 底孔）
- 形位公差（GB/T 1182）：压紧端面垂直度 ≤ 0.010 mm（端面倾斜 ≤ 1.0 mrad / 206.3″），外圆同轴度 ≤ 0.010 mm；表面粗糙度 Ra 0.8

### 零件：散热筒-v1
- 材料与表面处理：Al 6061-T6，黑色阳极氧化，氧化膜厚 8~14 μm（发射率 ε ≥ 0.85）
- 关键配合尺寸：外圆 φ11 H7/g6（成品氧化后按 φ11.00 g6 管控，机加前预留氧化膜厚补偿），内孔 φ8.45 H8，LD 座孔 φ5.60 H7（增设防转定位凸台）
- 形位公差（GB/T 1182）：LD 安装端面平面度 ≤ 0.010 mm，端面垂直度 ≤ 0.010 mm（端面偏斜 ≤ 1.5 mrad / 309.4″），φ11 外圆与 φ8.45 内孔同轴度 ≤ 0.010 mm；LD 贴合端面表面粗糙度 Ra 0.8

### 零件：封盖-v1
- 材料与表面处理：Al 6061-T6，黑色阳极氧化，氧化膜厚 8~14 μm
- 关键配合尺寸（ECN 改直推密封）：导向外圆 φ10.95 -0.02/-0.05 mm（原 STEP 为 φ10.80 mm），增设线径 1.0 mm 氟橡胶 FKM O 型圈槽（预压缩率 18%~25%）；尾腔轴向容线净空扩展至 ≥ 4.50 mm，配聚酰亚胺 PI 绝缘垫片
- 形位公差（GB/T 1182）：外圆跳动 ≤ 0.010 mm，表面粗糙度 Ra 0.8

### 零件：主外壳-v1
- 材料与表面处理：Al 6061-T6，黑色阳极氧化，氧化膜厚 8~14 μm（ε ≥ 0.85）
- 关键配合尺寸：主筒孔 φ11 H7/g6（成品 φ11.00 H7），前端柱面镜矩形窗口槽 23.16×4.16 mm（单边 0.08 mm 柔性胶缓冲，周圈增设 0.40×0.35 mm 环形储胶槽与 0.30 mm 挡胶止口）；侧壁工艺通孔（φ1.60/φ2.50/φ3.00 mm）外口增设深 0.80 mm、扩径 +0.80 mm 阶梯封堵沉孔配 FKM 黑色防尘遮光盲塞
- 形位公差（GB/T 1182）：Z=0 安装底面平面度 ≤ 0.010 mm，主筒孔相对底面平行度 ≤ 0.010 mm，窗口贴合面垂直度 ≤ 0.010 mm；表面粗糙度 Ra 0.8

## 4. 胶粘剂、导热界面材料与烘烤除气工艺规范 (PROC-DEMO-LLP-V3-002)
- 光腔无硅禁令：所有内腔结构胶、窗口密封胶及导热界面材料（TIM）强制无硅（Silicone-Free），满足 ASTM E595 低挥发标准（TML ≤ 1.0%，CVCM ≤ 0.10%）
- 主动对准双固化结构胶：EP30-2-SF（无硅 UV+热双固化光学结构胶，体积收缩率 ≤ 1.5%，替代 1.5%~3.0% 常规单 UV 胶；盲区 FTIR 固化转化率 ≥ 95%）
- 窗口柔性密封胶：MB-FLEX-SF（无硅低模量柔性密封胶，T_g ≤ -60°C，满足 ASTM E595 TML ≤ 1.0%、CVCM ≤ 0.10%）
- 无硅导热界面材料：TIM-SF-30（无硅高导热垫片/导热膏，k_TIM ≥ 2.5 W/(m·K)，ASTM E595 TML ≤ 1.0%、CVCM ≤ 0.10%）
- 烘烤除气工艺：封盖与窗口最终气密闭合前执行 +65°C 真空/高纯氮气吹扫烘烤除气
"""


def read_text_compat(file_path: Path) -> str:
    """Read a text file with UTF-8-SIG primary decoding and GB18030 fallback.

    :param file_path: Path to the input text or markdown file.
    """
    raw = file_path.read_bytes()
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def extract_text_from_pdf(pdf_path: Path) -> str:
    """Extract embedded text from a 2D engineering drawing PDF using available PDF backends.

    :param pdf_path: Path to the input PDF file.
    """
    if not pdf_path.is_file():
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")

    for backend in ("pymupdf", "fitz", "pypdf", "pdfplumber"):
        try:
            if backend in ("pymupdf", "fitz"):
                mod = __import__(backend)
                doc = mod.open(str(pdf_path))
                try:
                    pages = [page.get_text("text") for page in doc]
                finally:
                    doc.close()
                return "\n".join(pages)
            if backend == "pypdf":
                mod = __import__("pypdf")
                reader = mod.PdfReader(str(pdf_path))
                return "\n".join((p.extract_text() or "") for p in reader.pages)
            if backend == "pdfplumber":
                mod = __import__("pdfplumber")
                with mod.open(str(pdf_path)) as pdf:
                    return "\n".join((p.extract_text() or "") for p in pdf.pages)
        except ImportError:
            continue
    raise RuntimeError(
        "PDF text extraction requested via --pdf, but none of pymupdf/pypdf/pdfplumber is installed. "
        "Provide pre-extracted text via --spec-text instead."
    )


def normalize_part_name(text: str) -> str:
    """Map free-form Chinese/English part text to canonical DEMO-LLP/STEP part name when matched.

    :param text: Free-form part header or line snippet.
    """
    for canonical, aliases in PART_ALIAS_RULES:
        for alias in aliases:
            if alias.lower() in text.lower():
                return canonical
    return text.strip() or "整机/通用"


def _add_unique(bucket: List[Dict[str, Any]], item: Dict[str, Any], dedup_key: Tuple[Any, ...], seen: set) -> None:
    """Append an extracted annotation dictionary to a list if its deduplication key is unseen.

    :param bucket: Target list of extracted annotation dictionaries.
    :param item: Extracted annotation dictionary to append.
    :param dedup_key: Hashable tuple identifying uniqueness.
    :param seen: Set tracking already-inserted deduplication keys.
    """
    if dedup_key not in seen:
        seen.add(dedup_key)
        bucket.append(item)


def parse_drawing_spec_text(text: str, source_name: str = "inline") -> Dict[str, Any]:
    """Parse ISO 10110, GB/T 1182/1800, material, environmental, and system specs from 2D text.

    :param text: Raw text extracted from 2D engineering drawings, OCR, or specification sheets.
    :param source_name: Logical source file name or label for traceability.
    """
    iso_10110: Dict[str, List[Dict[str, Any]]] = {
        "code_0": [],
        "code_1": [],
        "code_2": [],
        "code_3": [],
        "code_4": [],
        "code_5": [],
        "ar_coating": [],
        "optical_params": [],
    }
    gbt_1182_1800: Dict[str, List[Dict[str, Any]]] = {
        "fits_and_dims": [],
        "gdt_tolerances": [],
        "surface_roughness": [],
        "coating_thickness": [],
    }
    materials_and_env: Dict[str, List[Dict[str, Any]]] = {
        "metal_grades": [],
        "glass_grades": [],
        "adhesive_and_seal_materials": [],
        "laser_wavelength_nm": [],
        "laser_safety_class": [],
        "operating_temp_c": [],
        "storage_temp_c": [],
        "ip_rating": [],
        "outgassing_e595": [],
    }
    system_specs: Dict[str, List[Dict[str, Any]]] = {
        "line_width_and_thermal_defocus": [],
        "uniformity_symmetry_smile": [],
        "stray_light_db": [],
        "ld_optical_electrical": [],
        "mechanical_vibration_shock": [],
        "electrical_insulation_pull": [],
        "lifetime_cleanliness_bakeout": [],
        "sealing_pressure_oring": [],
        "optical_dof_and_alignment": [],
        "structural_features": [],
    }

    seen: set = set()
    current_section = "通用"
    current_part = "整机/通用"

    # Pre-compiled patterns
    iso_code_pat = re.compile(r"(?<![A-Za-z0-9./])([0-5])/\s*(?!e[²2\^])([^;\n；|，,（(]{1,42})")
    ar_aoi_pat = re.compile(
        r"AOI\s*=\s*(\d+(?:\.\d+)?)\s*°[^;\n；，,]{0,24}?(R(?:_avg)?)\s*([≤<=])\s*(\d+(?:\.\d+)?)\s*%",
        re.IGNORECASE,
    )
    fit_diam_pat = re.compile(
        r"[φΦ∅]\s*(\d+(?:\.\d+)?)\s*"
        r"(?:([A-Za-z]{1,2}\d{1,2}(?:/[A-Za-z]{1,2}\d{1,2})?)"
        r"|\(\s*([+-]\d+(?:\.\d+)?\s*/\s*[+-]?\d+(?:\.\d+)?)\s*\)"
        r"|([+-]\d+(?:\.\d+)?\s*/\s*[+-]?\d+(?:\.\d+)?))",
    )
    plain_diam_upgrade_pat = re.compile(
        r"(?:升级为|改为|扩孔至|调整为)\s*[φΦ∅]\s*(\d+(?:\.\d+)?)\s*mm(?:\s*[（(]原\s*[φΦ∅]?\s*(\d+(?:\.\d+)?)\s*mm[）)])?"
    )
    thread_pat = re.compile(r"\b(M\d+(?:\.\d+)?\s*[×xX]\s*\d+(?:\.\d+)?)\b")
    rect_slot_pat = re.compile(
        r"(?:矩形窗口槽|矩形槽|安装槽)[^0-9]{0,12}(\d+(?:\.\d+)?)\s*[×xX]\s*(\d+(?:\.\d+)?)\s*mm"
    )
    gdt_pat = re.compile(
        r"(同轴度|平面度|垂直度|平行度|圆跳动|全跳动|跳动|对称度|位置度|圆度|圆柱度)"
        r"\s*([≤<=]?\s*\d+(?:\.\d+)?\s*(?:mm|μm|um|mrad))",
        re.IGNORECASE,
    )
    ra_pat = re.compile(r"\b(R[az])\s*([≤<=]?\s*\d+(?:\.\d+)?(?:\s*~\s*\d+(?:\.\d+)?)?)\s*(μm|um)?", re.IGNORECASE)
    anodize_pat = re.compile(
        r"(?:阳极氧化|氧化膜厚|硬质阳极氧化)[^;\n；]{0,20}?(\d+(?:\.\d+)?\s*[~～-]\s*\d+(?:\.\d+)?|\d+(?:\.\d+)?\s*±\s*\d+(?:\.\d+)?)\s*(μm|um)",
        re.IGNORECASE,
    )
    emissivity_pat = re.compile(r"ε\s*[≥>=]\s*(\d+(?:\.\d+)?)")

    metal_pat = re.compile(
        r"\b(Al\s*6061-T6|6061-T6|Al\s*7075-T6|7075-T6|Al\s*6063-T5|SUS\s*304|SUS\s*316L?|H62|C3604|Ti-6Al-4V|Invar\s*36)\b",
        re.IGNORECASE,
    )
    glass_pat = re.compile(
        r"\b(H-K9L|N-BK7|BK7|H-ZF52|H-FK61|H-LaK52|D-ZK3|N-SF11|JGS1|CaF2|Fused\s+Silica)\b",
        re.IGNORECASE,
    )
    adhesive_pat = re.compile(
        r"(EP30-2(?:-SF)?|MB-FLEX-SF|TIM-SF-30|NOA\s*\d+|MasterBond[^\s，,）)]*|氟橡胶\s*FKM|FKM|EPDM|聚酰亚胺\s*PI|无硅[^，,；;\n]{0,18}?(?:结构胶|密封胶|导热[脂垫片膏]|导热界面材料))"
    )
    wavelength_pat = re.compile(r"\b(405|450|488|520|532|635|650|785|808|905|940|1064)\s*nm\b", re.IGNORECASE)
    safety_pat = re.compile(r"\b(Class\s*[1234][MRB]?|GB\s*7247\.1|IEC\s*60825-1)\b", re.IGNORECASE)
    temp_range_pat = re.compile(r"([+-]?\d+)\s*[~～-]\s*([+-]?\d+)\s*°C")
    ip_pat = re.compile(r"\b(IP\s*[0-6][0-9X])\b", re.IGNORECASE)
    e595_pat = re.compile(
        r"(ASTM\s*E595|TML\s*[≤<=]\s*\d+(?:\.\d+)?%|CVCM\s*[≤<=]\s*\d+(?:\.\d+)?%|Silicone-Free|无硅|体积收缩率\s*[≤<=]\s*\d+(?:\.\d+)?%)",
        re.IGNORECASE,
    )

    for line_no, raw_line in enumerate(text.splitlines(), 1):
        line = raw_line.strip()
        if not line:
            continue

        # Track section & part headings
        if line.startswith("#"):
            heading = line.lstrip("#").strip()
            current_section = heading
            if "零件" in heading or any(
                any(al.lower() in heading.lower() for al in aliases) for _, aliases in PART_ALIAS_RULES
            ):
                current_part = normalize_part_name(heading)
            elif any(k in heading for k in ("整机", "环境", "工艺", "胶粘剂")):
                current_part = "整机/通用"
            continue

        # Line-level part override if explicitly named
        line_part = current_part
        if line_part == "整机/通用":
            detected = normalize_part_name(line)
            if detected != line:
                line_part = detected

        # 1. ISO 10110 codes 0/ .. 5/
        for m in iso_code_pat.finditer(line):
            digit = m.group(1)
            val = m.group(2).strip()
            # Guard against dates like 2026/04 or ratios like 10/0 inside tolerance strings
            prefix_char = line[m.start() - 1] if m.start() > 0 else " "
            if prefix_char in ("+", "-", ".") or val.startswith(("0 ", "0)", "0 mm")):
                continue
            code_key = f"code_{digit}"
            _add_unique(
                iso_10110[code_key],
                {
                    "code": f"{digit}/",
                    "value": val,
                    "raw": m.group(0).strip(),
                    "part": line_part,
                    "section": current_section,
                    "source": source_name,
                    "line": line_no,
                },
                ("iso", digit, val, line_part),
                seen,
            )

        # Wide-angle AR coating
        for m in ar_aoi_pat.finditer(line):
            aoi_deg = float(m.group(1))
            refl_pct = float(m.group(4))
            _add_unique(
                iso_10110["ar_coating"],
                {
                    "aoi_deg": aoi_deg,
                    "metric": m.group(2),
                    "limit_pct": refl_pct,
                    "raw": m.group(0).strip(),
                    "part": line_part,
                    "source": source_name,
                    "line": line_no,
                },
                ("ar", aoi_deg, refl_pct, line_part),
                seen,
            )

        # Optical parameters (EFL, R, Slope Error, K/R_apex, PV/RMS, orientation)
        if any(
            kw in line
            for kw in (
                "EFL",
                "R_apex",
                "Slope Error",
                "曲率半径",
                "PV",
                "RMS",
                "浅弧面",
                "法兰台面",
                "非球面",
                "中心厚",
                "楔角",
                "中心偏",
            )
        ):
            _add_unique(
                iso_10110["optical_params"],
                {
                    "part": line_part,
                    "text": line,
                    "source": source_name,
                    "line": line_no,
                },
                ("opt_param", line_no, source_name),
                seen,
            )

        # 2. GB/T 1800 fits & dimensions
        for m in fit_diam_pat.finditer(line):
            nom = float(m.group(1))
            tol = (m.group(2) or m.group(3) or m.group(4) or "").strip()
            # Look for explicit prior STEP diameter mention on the same line, e.g., 原 STEP 仅 φ3.50 mm
            ref_match = re.search(r"原\s*(?:STEP)?\s*(?:为|仅)?\s*[φΦ∅]\s*(\d+(?:\.\d+)?)", line)
            ref_mm = float(ref_match.group(1)) if ref_match else None
            _add_unique(
                gbt_1182_1800["fits_and_dims"],
                {
                    "kind": "diameter",
                    "part": line_part,
                    "nominal_mm": nom,
                    "fit_or_tol": tol,
                    "ref_step_mm": ref_mm,
                    "raw": m.group(0).strip(),
                    "context": line,
                    "source": source_name,
                    "line": line_no,
                },
                ("fit_diam", line_part, nom, tol),
                seen,
            )

        for m in plain_diam_upgrade_pat.finditer(line):
            nom = float(m.group(1))
            ref_mm = float(m.group(2)) if m.group(2) else None
            _add_unique(
                gbt_1182_1800["fits_and_dims"],
                {
                    "kind": "diameter",
                    "part": line_part,
                    "nominal_mm": nom,
                    "fit_or_tol": "ECN_UPGRADE",
                    "ref_step_mm": ref_mm,
                    "raw": m.group(0).strip(),
                    "context": line,
                    "source": source_name,
                    "line": line_no,
                },
                ("fit_diam_upg", line_part, nom),
                seen,
            )

        for m in thread_pat.finditer(line):
            _add_unique(
                gbt_1182_1800["fits_and_dims"],
                {
                    "kind": "thread",
                    "part": line_part,
                    "nominal_mm": None,
                    "fit_or_tol": m.group(1),
                    "ref_step_mm": None,
                    "raw": m.group(1),
                    "context": line,
                    "source": source_name,
                    "line": line_no,
                },
                ("thread", line_part, m.group(1)),
                seen,
            )

        for m in rect_slot_pat.finditer(line):
            w_mm = float(m.group(1))
            h_mm = float(m.group(2))
            _add_unique(
                gbt_1182_1800["fits_and_dims"],
                {
                    "kind": "rect_slot",
                    "part": line_part,
                    "nominal_mm": [w_mm, h_mm],
                    "fit_or_tol": "RECT_SLOT",
                    "ref_step_mm": [23.0, 4.0] if (22.5 <= w_mm <= 24.0 and 3.5 <= h_mm <= 4.5) else None,
                    "raw": f"{w_mm:.2f}×{h_mm:.2f} mm",
                    "context": line,
                    "source": source_name,
                    "line": line_no,
                },
                ("rect_slot", line_part, w_mm, h_mm),
                seen,
            )

        # GD&T (GB/T 1182)
        for m in gdt_pat.finditer(line):
            _add_unique(
                gbt_1182_1800["gdt_tolerances"],
                {
                    "characteristic": m.group(1),
                    "value": m.group(2).strip(),
                    "raw": m.group(0).strip(),
                    "part": line_part,
                    "source": source_name,
                    "line": line_no,
                },
                ("gdt", line_part, m.group(1), m.group(2).strip()),
                seen,
            )

        # Surface roughness
        for m in ra_pat.finditer(line):
            val = m.group(2).strip()
            unit = m.group(3) or "μm"
            _add_unique(
                gbt_1182_1800["surface_roughness"],
                {
                    "symbol": m.group(1),
                    "value": f"{val} {unit}".strip(),
                    "raw": m.group(0).strip(),
                    "part": line_part,
                    "source": source_name,
                    "line": line_no,
                },
                ("ra", line_part, m.group(1), val),
                seen,
            )

        # Anodizing / coating thickness
        for m in anodize_pat.finditer(line):
            eps_m = emissivity_pat.search(line)
            _add_unique(
                gbt_1182_1800["coating_thickness"],
                {
                    "thickness": f"{m.group(1)} {m.group(2)}",
                    "emissivity": f"ε ≥ {eps_m.group(1)}" if eps_m else None,
                    "raw": m.group(0).strip(),
                    "part": line_part,
                    "source": source_name,
                    "line": line_no,
                },
                ("anodize", line_part, m.group(1)),
                seen,
            )

        # 3. Materials & Environment
        for m in metal_pat.finditer(line):
            _add_unique(
                materials_and_env["metal_grades"],
                {"grade": m.group(1).strip(), "part": line_part, "source": source_name, "line": line_no},
                ("metal", m.group(1).strip().upper(), line_part),
                seen,
            )

        for m in glass_pat.finditer(line):
            _add_unique(
                materials_and_env["glass_grades"],
                {"grade": m.group(1).strip(), "part": line_part, "source": source_name, "line": line_no},
                ("glass", m.group(1).strip().upper(), line_part),
                seen,
            )

        for m in adhesive_pat.finditer(line):
            _add_unique(
                materials_and_env["adhesive_and_seal_materials"],
                {
                    "material": m.group(1).strip(),
                    "context": line,
                    "part": line_part,
                    "source": source_name,
                    "line": line_no,
                },
                ("adh", m.group(1).strip(), line_no),
                seen,
            )

        for m in wavelength_pat.finditer(line):
            wl = int(m.group(1))
            _add_unique(
                materials_and_env["laser_wavelength_nm"],
                {"wavelength_nm": wl, "raw": m.group(0), "context": line, "source": source_name, "line": line_no},
                ("wl", wl),
                seen,
            )

        for m in safety_pat.finditer(line):
            _add_unique(
                materials_and_env["laser_safety_class"],
                {"standard_or_class": m.group(1).strip(), "context": line, "source": source_name, "line": line_no},
                ("safety", m.group(1).strip().upper()),
                seen,
            )

        for m in temp_range_pat.finditer(line):
            t_low, t_high = int(m.group(1)), int(m.group(2))
            pre_ctx = line[max(0, m.start() - 12) : m.start()]
            if "工作" in pre_ctx:
                bucket_k = "operating_temp_c"
            elif "存储" in pre_ctx or t_low <= -35 or t_high >= 80:
                bucket_k = "storage_temp_c"
            else:
                bucket_k = "operating_temp_c"
            _add_unique(
                materials_and_env[bucket_k],
                {"min_c": t_low, "max_c": t_high, "raw": m.group(0), "source": source_name, "line": line_no},
                (bucket_k, t_low, t_high),
                seen,
            )

        for m in ip_pat.finditer(line):
            code = re.sub(r"\s+", "", m.group(1).upper())
            _add_unique(
                materials_and_env["ip_rating"],
                {"rating": code, "context": line, "source": source_name, "line": line_no},
                ("ip", code),
                seen,
            )

        for m in e595_pat.finditer(line):
            _add_unique(
                materials_and_env["outgassing_e595"],
                {"clause": m.group(1).strip(), "context": line, "source": source_name, "line": line_no},
                ("e595", m.group(1).strip().upper(), line_no),
                seen,
            )

        # 4. System & process spec clauses for DFMEA reconciliation
        spec_buckets: List[Tuple[str, Tuple[str, ...]]] = [
            ("line_width_and_thermal_defocus", ("FWHM", "Despace", "热离焦", "热漂移", "dλ/dT", "温升", "温差")),
            ("uniformity_symmetry_smile", ("均匀度", "涟漪", "不对称度", "对称度", "Smile", "Bow", "直线度", "峰均比")),
            ("stray_light_db", ("杂散光", "鬼影", "-30 dB", "0.1%")),
            ("ld_optical_electrical", ("发散角", "Binning", "贴装偏心", "像散", "电热耗散", "T_case", "结温", "光斑波动")),
            ("mechanical_vibration_shock", ("振动", "冲击", "50G", "滑移")),
            ("electrical_insulation_pull", ("绝缘电阻", "100 MΩ", "拉力", "20 N", "扭转角", "PI 绝缘")),
            ("lifetime_cleanliness_bakeout", ("寿命", "10000 h", "500 h", "洁净度", "5.0 μm", "烘烤除气", "FTIR", "95%", "透过率衰减")),
            ("sealing_pressure_oring", ("压差", "O 型圈", "预压缩率", "气密检漏", "盲塞", "储胶槽", "沉孔")),
            ("optical_dof_and_alignment", ("Roll", "Tilt", "Decenter", "滚转", "偏心", "倾角", "俯仰", "偏摆", "溢胶")),
            ("structural_features", ("尾腔", "4.50 mm", "避胶", "止口", "沉孔", "法兰台面", "防转定位凸台")),
        ]
        for bname, kws in spec_buckets:
            if any(k in line for k in kws):
                _add_unique(
                    system_specs[bname],
                    {"part": line_part, "text": line, "source": source_name, "line": line_no},
                    ("sys", bname, line_no, source_name),
                    seen,
                )

    summary_counts = {
        "iso_10110_codes": sum(len(iso_10110[f"code_{d}"]) for d in range(6)),
        "iso_10110_code_types_present": [f"{d}/" for d in range(6) if iso_10110[f"code_{d}"]],
        "ar_coating_specs": len(iso_10110["ar_coating"]),
        "gbt_fits_and_dims": len(gbt_1182_1800["fits_and_dims"]),
        "gbt_gdt_tolerances": len(gbt_1182_1800["gdt_tolerances"]),
        "surface_roughness": len(gbt_1182_1800["surface_roughness"]),
        "coating_thickness": len(gbt_1182_1800["coating_thickness"]),
        "metal_grades": len(materials_and_env["metal_grades"]),
        "glass_grades": len(materials_and_env["glass_grades"]),
        "laser_wavelengths": len(materials_and_env["laser_wavelength_nm"]),
        "laser_safety_refs": len(materials_and_env["laser_safety_class"]),
        "temp_ranges": len(materials_and_env["operating_temp_c"]) + len(materials_and_env["storage_temp_c"]),
        "ip_ratings": len(materials_and_env["ip_rating"]),
        "outgassing_e595_clauses": len(materials_and_env["outgassing_e595"]),
    }

    return {
        "sources": [source_name],
        "summary_counts": summary_counts,
        "iso_10110": iso_10110,
        "gbt_1182_1800": gbt_1182_1800,
        "materials_and_env": materials_and_env,
        "system_specs": system_specs,
    }


def merge_parsed_specs(parsed_list: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Merge multiple parsed 2D drawing / specification payloads into one consolidated dictionary.

    :param parsed_list: List of dictionaries returned by ``parse_drawing_spec_text``.
    """
    if not parsed_list:
        return parse_drawing_spec_text("", source_name="empty")
    if len(parsed_list) == 1:
        return parsed_list[0]

    merged: Dict[str, Any] = {
        "sources": [],
        "summary_counts": {},
        "iso_10110": {k: [] for k in parsed_list[0]["iso_10110"]},
        "gbt_1182_1800": {k: [] for k in parsed_list[0]["gbt_1182_1800"]},
        "materials_and_env": {k: [] for k in parsed_list[0]["materials_and_env"]},
        "system_specs": {k: [] for k in parsed_list[0]["system_specs"]},
    }
    for p in parsed_list:
        merged["sources"].extend(p.get("sources", []))
        for top_key in ("iso_10110", "gbt_1182_1800", "materials_and_env", "system_specs"):
            for sub_key, items in p.get(top_key, {}).items():
                merged[top_key].setdefault(sub_key, []).extend(items)

    merged["summary_counts"] = {
        "iso_10110_codes": sum(len(merged["iso_10110"][f"code_{d}"]) for d in range(6)),
        "iso_10110_code_types_present": [f"{d}/" for d in range(6) if merged["iso_10110"][f"code_{d}"]],
        "ar_coating_specs": len(merged["iso_10110"]["ar_coating"]),
        "gbt_fits_and_dims": len(merged["gbt_1182_1800"]["fits_and_dims"]),
        "gbt_gdt_tolerances": len(merged["gbt_1182_1800"]["gdt_tolerances"]),
        "surface_roughness": len(merged["gbt_1182_1800"]["surface_roughness"]),
        "coating_thickness": len(merged["gbt_1182_1800"]["coating_thickness"]),
        "metal_grades": len(merged["materials_and_env"]["metal_grades"]),
        "glass_grades": len(merged["materials_and_env"]["glass_grades"]),
        "laser_wavelengths": len(merged["materials_and_env"]["laser_wavelength_nm"]),
        "laser_safety_refs": len(merged["materials_and_env"]["laser_safety_class"]),
        "temp_ranges": len(merged["materials_and_env"]["operating_temp_c"])
        + len(merged["materials_and_env"]["storage_temp_c"]),
        "ip_ratings": len(merged["materials_and_env"]["ip_rating"]),
        "outgassing_e595_clauses": len(merged["materials_and_env"]["outgassing_e595"]),
    }
    return merged


def load_dfmea_rows_readonly(xlsx_path: Path) -> List[Dict[str, Any]]:
    """Read DFMEA data rows from the ``DFMEA表格`` worksheet without modifying the workbook.

    :param xlsx_path: Path to the target 5th-Ed DFMEA Excel workbook (.xlsx).
    """
    import openpyxl

    if not xlsx_path.is_file():
        raise FileNotFoundError(f"DFMEA workbook not found: {xlsx_path}")

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=False)
    try:
        if "DFMEA表格" not in wb.sheetnames:
            raise ValueError(f"Sheet 'DFMEA表格' not found in {xlsx_path.name}: {wb.sheetnames}")
        ws = wb["DFMEA表格"]
        rows: List[Dict[str, Any]] = []
        for row_idx, raw_row in enumerate(ws.iter_rows(min_row=10, max_col=28, values_only=True), start=10):
            if all(v in (None, "") for v in raw_row[:15]):
                continue
            cells: Dict[int, str] = {}
            for col_idx, val in enumerate(raw_row, start=1):
                if val is not None and str(val).strip() != "":
                    cells[col_idx] = str(val)
            rows.append(
                {
                    "row_num": row_idx,
                    "row_id": f"R{row_idx}",
                    "parent_element": cells.get(1, ""),
                    "focus_element": cells.get(2, ""),
                    "child_element": cells.get(3, ""),
                    "cells": cells,
                }
            )
        return rows
    finally:
        wb.close()


def _find_related_dfmea_rows(part_name: str, feature_hint: str, dfmea_rows: List[Dict[str, Any]]) -> List[str]:
    """Find DFMEA row IDs whose focus or child element matches a given part and optional feature hint.

    :param part_name: Canonical STEP part name.
    :param feature_hint: Short dimension or feature string to narrow matches.
    :param dfmea_rows: List of DFMEA rows loaded by ``load_dfmea_rows_readonly``.
    """
    short_key = part_name.split("-")[0]
    matched: List[str] = []
    for row in dfmea_rows:
        header_txt = f"{row['focus_element']} {row['child_element']}"
        if short_key in header_txt or part_name in header_txt:
            if not feature_hint or feature_hint in " ".join(row["cells"].values()):
                matched.append(row["row_id"])
    if not matched:
        for row in dfmea_rows:
            if short_key in f"{row['focus_element']} {row['child_element']}":
                matched.append(row["row_id"])
    return matched[:6]


def detect_3d_2d_conflicts(
    parsed_2d: Dict[str, Any],
    step_report: Dict[str, Any],
    dfmea_rows: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Compare 2D annotated fits/dimensions against 3D STEP cylindrical and envelope measurements.

    :param parsed_2d: Consolidated 2D annotation dictionary from ``parse_drawing_spec_text``.
    :param step_report: Parsed ``report.json`` dictionary from step-document-reader.
    :param dfmea_rows: List of DFMEA row dictionaries for cross-referencing alerts.
    """
    instances = step_report.get("model", {}).get("instances", [])
    step_by_name: Dict[str, Dict[str, Any]] = {
        str(inst.get("MeshName") or inst.get("node") or "unknown"): inst for inst in instances
    }

    conflict_alerts: List[Dict[str, Any]] = []
    matched_dims: List[Dict[str, Any]] = []
    ambiguous_dims: List[Dict[str, Any]] = []
    alert_idx = 1

    for dim in parsed_2d.get("gbt_1182_1800", {}).get("fits_and_dims", []):
        kind = dim.get("kind")
        part_2d = str(dim.get("part") or "")
        step_inst = step_by_name.get(part_2d)

        # Fallback fuzzy lookup if part_2d is a partial name
        if step_inst is None and part_2d and part_2d != "整机/通用":
            for sname, sinst in step_by_name.items():
                if part_2d.split("-")[0] in sname or sname.split("-")[0] in part_2d:
                    step_inst = sinst
                    part_2d = sname
                    break

        if step_inst is None:
            continue

        if kind == "diameter" and dim.get("nominal_mm") is not None:
            d2d = float(dim["nominal_mm"])
            step_cyls = sorted(float(x) for x in step_inst.get("brep", {}).get("cylindricalDiametersMm", []))
            ref_mm = dim.get("ref_step_mm")
            if not step_cyls:
                if ref_mm is not None:
                    conflict_alerts.append(
                        {
                            "alert_id": f"CONF-{alert_idx:02d}",
                            "severity": "HIGH",
                            "conflict_type": "STEP_ANCHOR_NOT_FOUND",
                            "part": part_2d,
                            "dim_2d_raw": dim["raw"],
                            "dim_2d_mm": d2d,
                            "step_nearest_mm": None,
                            "ref_step_mm": float(ref_mm),
                            "delta_mm": None,
                            "delta_um": None,
                            "step_all_cylinders_mm": [],
                            "source_line": f"{dim['source']}:L{dim['line']}",
                            "related_dfmea_rows": _find_related_dfmea_rows(part_2d, f"{float(ref_mm):.1f}", dfmea_rows),
                            "message": f"🟠 显式锚点缺失：{part_2d} 2D 引用 φ{float(ref_mm):.2f} mm，但 STEP 无任何圆柱特征！",
                            "action_required": f"核对 {part_2d} 特征 ID 与 STEP 升版状态。",
                        }
                    )
                    alert_idx += 1
                continue

            # Check explicit STEP reference anchor FIRST so unrelated same-diameter cylinders never mask drift
            anchored_3d: Optional[float] = None
            if ref_mm is not None:
                ref_hits = [d3 for d3 in step_cyls if abs(d3 - float(ref_mm)) <= 0.01]
                if not ref_hits:
                    conflict_alerts.append(
                        {
                            "alert_id": f"CONF-{alert_idx:02d}",
                            "severity": "HIGH",
                            "conflict_type": "STEP_ANCHOR_NOT_FOUND",
                            "part": part_2d,
                            "dim_2d_raw": dim["raw"],
                            "dim_2d_mm": d2d,
                            "step_nearest_mm": None,
                            "ref_step_mm": float(ref_mm),
                            "delta_mm": None,
                            "delta_um": None,
                            "step_all_cylinders_mm": step_cyls,
                            "source_line": f"{dim['source']}:L{dim['line']}",
                            "related_dfmea_rows": _find_related_dfmea_rows(part_2d, f"{float(ref_mm):.1f}", dfmea_rows),
                            "message": (
                                f"🟠 显式锚点缺失：{part_2d} 2D 图纸引用 STEP 基准直径 φ{float(ref_mm):.2f} mm，"
                                f"但当前 STEP 圆柱列表 {step_cyls} 中未找到对应特征，禁止静默回退！"
                            ),
                            "action_required": f"核对 {part_2d} 特征 ID 与 STEP 升版状态。",
                        }
                    )
                    alert_idx += 1
                    continue
                if len(ref_hits) > 1:
                    ambiguous_dims.append(
                        {
                            "part": part_2d,
                            "dim_2d": dim["raw"],
                            "ref_step_mm": float(ref_mm),
                            "step_diameter_mm": ref_hits,
                            "status": "AMBIGUOUS_MULTIPLE_ANCHOR_CANDIDATES",
                            "note": "同零件存在多个落在显式锚点容差内的候选圆柱，须补齐特征ID确认",
                        }
                    )
                    continue
                anchored_3d = ref_hits[0]
                if abs(d2d - anchored_3d) <= 0.005:
                    note = "3D 显式锚定圆柱直径与 2D 图纸一致"
                    if "H7/g6" in str(dim.get("fit_or_tol", "")) or "H7" in str(dim.get("fit_or_tol", "")):
                        note += "（2D 已补齐公差带，机加须扣减氧化膜厚补偿）"
                    matched_dims.append(
                        {
                            "part": part_2d,
                            "dim_2d": dim["raw"],
                            "step_diameter_mm": anchored_3d,
                            "status": "MATCHED_ANCHORED_NOMINAL",
                            "note": note,
                        }
                    )
                    continue
            else:
                exact_hits = [d3 for d3 in step_cyls if abs(d2d - d3) <= 0.005]
                if len(exact_hits) == 1:
                    note = "3D 标称圆柱直径与 2D 图纸一致"
                    if "H7/g6" in str(dim.get("fit_or_tol", "")) or "H7" in str(dim.get("fit_or_tol", "")):
                        note += "（2D 已补齐公差带，机加须扣减氧化膜厚补偿）"
                    matched_dims.append(
                        {
                            "part": part_2d,
                            "dim_2d": dim["raw"],
                            "step_diameter_mm": exact_hits[0],
                            "status": "MATCHED_NOMINAL",
                            "note": note,
                        }
                    )
                    continue
                if len(exact_hits) > 1:
                    ambiguous_dims.append(
                        {
                            "part": part_2d,
                            "dim_2d": dim["raw"],
                            "step_diameter_mm": exact_hits,
                            "status": "AMBIGUOUS_MULTIPLE_CANDIDATES",
                            "note": "同零件存在多个相同标称直径圆柱，须补齐特征ID或显式锚点确认",
                        }
                    )
                    continue

            # Determine comparison 3D diameter (explicit reference anchor if matched, else nearest STEP cylinder)
            if anchored_3d is not None:
                nearest_3d = anchored_3d
            else:
                nearest_3d = min(step_cyls, key=lambda d3: abs(d2d - d3))

            delta_mm = round(d2d - nearest_3d, 4)
            if abs(delta_mm) > 0.005 and abs(delta_mm) <= 2.0:
                severity = "CRITICAL" if abs(delta_mm) >= 0.5 else "HIGH"
                rel_rows = _find_related_dfmea_rows(part_2d, f"{nearest_3d:.1f}", dfmea_rows)
                conflict_alerts.append(
                    {
                        "alert_id": f"CONF-{alert_idx:02d}",
                        "severity": severity,
                        "conflict_type": "3D_MODEL_LAGS_2D_DRAWING",
                        "part": part_2d,
                        "dim_2d_raw": dim["raw"],
                        "dim_2d_mm": d2d,
                        "step_nearest_mm": nearest_3d,
                        "delta_mm": delta_mm,
                        "delta_um": round(delta_mm * 1000.0, 1),
                        "step_all_cylinders_mm": step_cyls,
                        "source_line": f"{dim['source']}:L{dim['line']}",
                        "related_dfmea_rows": rel_rows,
                        "message": (
                            f"🔴 3D 模型滞后于 2D 图纸：{part_2d} 2D 图纸已标注 {dim['raw']}，"
                            f"但 STEP 实测圆柱面仍为 φ{nearest_3d:.2f} mm（差值 {delta_mm:+.3f} mm / {delta_mm * 1000:+.1f} μm）"
                        ),
                        "action_required": (
                            f"按 2D 图纸 {dim['raw']} 同步升版 3D STEP 零件 {part_2d}，并重新执行 step-document-reader 与 drbfm_step_diff.py 复核。"
                        ),
                    }
                )
                alert_idx += 1

        elif kind == "rect_slot" and isinstance(dim.get("nominal_mm"), list):
            w2d, h2d = float(dim["nominal_mm"][0]), float(dim["nominal_mm"][1])
            ref_rect = dim.get("ref_step_mm")
            # Compare expanded window pocket on housing against mating glass extent in STEP
            glass_inst = step_by_name.get("柱面镜-v1")
            if glass_inst and ref_rect:
                g_ext = sorted(float(x) for x in glass_inst.get("extentMm", []))
                # 柱面镜 extent is [4.0, 5.0, 23.0] -> window aperture 23.0 x 4.0
                if len(g_ext) == 3 and abs(g_ext[2] - ref_rect[0]) < 0.05 and abs(g_ext[0] - ref_rect[1]) < 0.05:
                    dw = round(w2d - g_ext[2], 3)
                    dh = round(h2d - g_ext[0], 3)
                    if abs(dw) > 0.01 or abs(dh) > 0.01:
                        rel_rows = _find_related_dfmea_rows(part_2d, "23.00", dfmea_rows)
                        conflict_alerts.append(
                            {
                                "alert_id": f"CONF-{alert_idx:02d}",
                                "severity": "HIGH",
                                "conflict_type": "3D_MODEL_LAGS_2D_DRAWING",
                                "part": part_2d,
                                "dim_2d_raw": dim["raw"],
                                "dim_2d_mm": [w2d, h2d],
                                "step_nearest_mm": [g_ext[2], g_ext[0]],
                                "delta_mm": [dw, dh],
                                "delta_um": [round(dw * 1000.0, 1), round(dh * 1000.0, 1)],
                                "step_all_cylinders_mm": [],
                                "source_line": f"{dim['source']}:L{dim['line']}",
                                "related_dfmea_rows": rel_rows,
                                "message": (
                                    f"🔴 3D 模型滞后于 2D 图纸：{part_2d} 前端窗口槽 2D 已扩槽至 {dim['raw']}，"
                                    f"但 v3 STEP 窗口仍与柱面镜 {g_ext[2]:.2f}×{g_ext[0]:.2f} mm 零标称间隙（差值 +{dw:.2f}/+{dh:.2f} mm）"
                                ),
                                "action_required": (
                                    f"同步扩宽 3D STEP {part_2d} 前端矩形槽至 {dim['raw']} 并补齐环形储胶槽及挡胶止口。"
                                ),
                            }
                        )
                        alert_idx += 1

    return {
        "conflict_count": len(conflict_alerts),
        "matched_count": len(matched_dims),
        "ambiguous_count": len(ambiguous_dims),
        "conflict_alerts": conflict_alerts,
        "matched_dimensions": matched_dims,
        "ambiguous_dimensions": ambiguous_dims,
    }


def _match_evidence_for_tag(
    tag: str,
    snippet: str,
    focus_element: str,
    parsed_2d: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    """Find structured 2D drawing / specification evidence that resolves a single DFMEA review tag.

    :param tag: Exact bracketed review marker (e.g. ``[需图纸/规格书复核]``).
    :param snippet: Local text clause immediately surrounding the review marker.
    :param focus_element: Focus element text from DFMEA Column B.
    :param parsed_2d: Consolidated 2D annotation dictionary from ``parse_drawing_spec_text``.
    """
    # Thermal FEA simulation-only review tags cannot be closed by static 2D drawings alone
    if "热仿真" in tag:
        return None
    if ("结温裕度" in snippet or "热仿真" in snippet) and "Ra" not in snippet and "平面度" not in snippet:
        return None

    iso = parsed_2d["iso_10110"]
    gbt = parsed_2d["gbt_1182_1800"]
    env = parsed_2d["materials_and_env"]
    sys_sp = parsed_2d["system_specs"]

    def _pick(items: List[Dict[str, Any]], keyword: str = "", category: str = "") -> Optional[Dict[str, Any]]:
        """Select the best matching evidence item from a parsed 2D annotation bucket.

        :param items: List of candidate annotation dictionaries.
        :param keyword: Optional substring filter to prioritize specific evidence.
        :param category: Human-readable category label for the reconciliation report.
        """
        if not items:
            return None
        chosen = None
        if keyword:
            for it in items:
                blob = json.dumps(it, ensure_ascii=False)
                if keyword.lower() in blob.lower():
                    chosen = it
                    break
        if chosen is None:
            chosen = items[0]
        return {
            "category": category,
            "evidence": chosen.get("text") or chosen.get("context") or chosen.get("raw") or json.dumps(chosen, ensure_ascii=False),
            "source_line": f"{chosen.get('source', 'spec')}:L{chosen.get('line', 0)}",
        }

    # Priority-ordered semantic matching rules anchored to parsed 2D structures
    if any(k in snippet for k in ("AOI=0", "AOI=45", "增透膜", "镀膜", "R<0.25", "R≤0.25")):
        res = _pick(iso["ar_coating"], "", "ISO 10110 宽角AR镀膜")
        if res:
            return res

    if any(k in snippet for k in ("ASTM E595", "TML", "CVCM", "无硅", "体积收缩率", "收缩率", "1.5%~3.0%")):
        res = _pick(env["outgassing_e595"], "", "无硅与ASTM E595低挥发规范")
        if res:
            return res

    if any(k in snippet for k in ("IP65", "IP67", "IP6X", "防尘", "气密", "泄漏率")):
        res = _pick(env["ip_rating"], "", "IP防护等级与气密规范")
        if res:
            return res

    if any(k in snippet for k in ("Class 2M", "Class 3R", "GB 7247.1", "IEC 60825", "AEL", "峰均比")):
        res = _pick(env["laser_safety_class"], "", "激光辐射安全等级")
        if res:
            return res

    if any(k in snippet for k in ("405nm", "450nm", "405 nm", "450 nm", "短波激光")):
        res = _pick(env["laser_wavelength_nm"], "", "激光工作波长")
        if res:
            return res

    if any(k in snippet for k in ("-40~+85", "-40°C", "低温-40", "冷浸")):
        res = _pick(env["storage_temp_c"], "", "存储温区规格")
        if res:
            return res

    if any(k in snippet for k in ("-20~+60", "-10~+50", "工作温区", "+60°C")):
        res = _pick(env["operating_temp_c"], "", "工作温区规格")
        if res:
            return res

    if any(k in snippet for k in ("Al 6061", "铝镜托", "23.0×10^-6")):
        res = _pick(env["metal_grades"], "6061", "金属材料牌号")
        if res:
            return res

    if any(k in snippet for k in ("光学玻璃", "玻璃牌号", "负 dn/dT", "7.1×10^-6", "牌号")):
        if "密封胶" in snippet or "TML" in snippet or "导热" in snippet or "TIM" in snippet:
            res = _pick(env["adhesive_and_seal_materials"], "", "胶粘剂/TIM受控牌号")
        else:
            res = _pick(env["glass_grades"], "", "光学玻璃牌号")
        if res:
            return res

    if any(k in snippet for k in ("Ra ", "Ra≤", "粗糙度", "平面度", "垂直度", "同轴度", "跳动")):
        res = _pick(gbt["surface_roughness"], "", "GB/T 表面粗糙度") or _pick(
            gbt["gdt_tolerances"], "", "GB/T 1182 形位公差"
        )
        if res:
            return res

    if any(k in snippet for k in ("阳极氧化", "氧化膜", "发射率", "ε ≥")):
        res = _pick(gbt["coating_thickness"], "", "阳极氧化膜厚与发射率")
        if res:
            return res

    if any(k in snippet for k in ("M8×0.5", "细牙螺纹")):
        res = _pick(gbt["fits_and_dims"], "M8", "GB/T 螺纹规格")
        if res:
            return res

    if any(k in snippet for k in ("PV", "λ/4", "λ/6", "RMS", "0.07λ", "0.05λ", "非球面", "EFL", "中心厚", "浅弧面", "法兰台面")):
        res = _pick(iso["code_0"], "", "ISO 10110 0/面形") or _pick(iso["optical_params"], "", "ISO 10110 光学零件图参数")
        if res:
            return res

    if any(k in snippet for k in ("R_apex", "Slope Error", "圆锥常数", "曲率半径", "R=17.80", "楔角", "平行度", "中心偏")):
        res = _pick(iso["optical_params"], "R_apex" if "R_apex" in snippet else ("17.80" if "17.80" in snippet else ""), "ISO 10110 光学公差")
        if res:
            return res

    if any(k in snippet for k in ("发散角", "Binning", "贴装偏心", "管帽封装", "电热耗散", "T_case", "光斑直径", "波动 ≤ ±8%")):
        res = _pick(sys_sp["ld_optical_electrical"], "", "TO-56 LD 光电规格书")
        if res:
            return res

    if any(k in snippet for k in ("FWHM", "束腰线宽", "50~80 μm", "Despace", "热漂移", "dλ/dT", "温升限值", "温差 ≤ 1.5 K")):
        res = _pick(sys_sp["line_width_and_thermal_defocus"], "", "系统线宽与热稳定规格")
        if res:
            return res

    if any(k in snippet for k in ("杂散光", "-30 dB", "0.1%")):
        res = _pick(sys_sp["stray_light_db"], "", "杂散光抑制规格")
        if res:
            return res

    if any(k in snippet for k in ("均匀度", "不对称度", "对称度", "Smile", "直线度", "扇形激光平面", "无双峰")):
        res = _pick(sys_sp["uniformity_symmetry_smile"], "", "线激光均匀性与直线度规格")
        if res:
            return res

    if any(k in snippet for k in ("绝缘电阻", "100 MΩ", "拉力", "20 N", "扭转角")):
        res = _pick(sys_sp["electrical_insulation_pull"], "", "电气绝缘与线缆拉拔规格")
        if res:
            return res

    if any(k in snippet for k in ("振动", "冲击", "50G", "轴向滑移")):
        res = _pick(sys_sp["mechanical_vibration_shock"], "", "机械振动与冲击规格")
        if res:
            return res

    if any(k in snippet for k in ("寿命", "10000 h", "功率衰减", "透过率衰减", "500 h", "烘烤", "+65°C", "FTIR", "颗粒", "5.0 μm")):
        res = _pick(sys_sp["lifetime_cleanliness_bakeout"], "", "寿命/洁净度/烘烤除气规范")
        if res:
            return res

    if any(k in snippet for k in ("呼吸压差", "预压缩率", "O 型圈", "储胶槽", "阶梯封堵沉孔", "4.50mm")):
        res = _pick(sys_sp["sealing_pressure_oring"], "", "密封与结构特征2D图纸") or _pick(
            sys_sp["structural_features"], "", "结构特征2D图纸"
        )
        if res:
            return res

    if any(k in snippet for k in ("Roll", "Tilt", "Decenter", "偏心", "倾角", "偏斜", "滚转", "溢胶", "同轴度", "方位对准", "端面倾斜", "精确定位", "精度预算")):
        res = _pick(sys_sp["optical_dof_and_alignment"], "", "光机自由度公差与2D图纸规范")
        if res:
            return res

    # Fallback: check if focus_element itself has direct 2D fits/dims or ISO codes
    canon_part = normalize_part_name(focus_element)
    for fit in gbt["fits_and_dims"]:
        if fit.get("part") == canon_part:
            return {
                "category": "GB/T 1800 配合图纸",
                "evidence": fit["context"],
                "source_line": f"{fit['source']}:L{fit['line']}",
            }
    return None


def reconcile_dfmea_review_tags(
    dfmea_rows: List[Dict[str, Any]],
    parsed_2d: Dict[str, Any],
) -> Dict[str, Any]:
    """Reconcile every ``[...复核...]`` marker in DFMEA rows against parsed 2D drawing/spec evidence.

    :param dfmea_rows: List of DFMEA rows loaded by ``load_dfmea_rows_readonly``.
    :param parsed_2d: Consolidated 2D annotation dictionary from ``parse_drawing_spec_text``.
    """
    resolved_items: List[Dict[str, Any]] = []
    residual_gaps: List[Dict[str, Any]] = []
    total_tags = 0

    for row in dfmea_rows:
        rid = row["row_id"]
        focus = row["focus_element"]
        for col_idx, cell_text in sorted(row["cells"].items()):
            for m in REVIEW_TAG_PATTERN.finditer(cell_text):
                total_tags += 1
                tag = m.group(0)
                lo = max(0, m.start() - 55)
                hi = min(len(cell_text), m.end() + 25)
                snippet = cell_text[lo:hi].replace("\n", " ").strip()
                evidence = _match_evidence_for_tag(tag, snippet, focus, parsed_2d)

                entry = {
                    "item_id": f"REV-{total_tags:03d}",
                    "row_id": rid,
                    "focus_element": focus,
                    "column": COL_NAMES.get(col_idx, f"Col{col_idx}"),
                    "review_tag": tag,
                    "clause_snippet": snippet,
                }
                if evidence is not None:
                    entry.update(
                        {
                            "status": "RESOLVED",
                            "matched_category": evidence["category"],
                            "matched_evidence": evidence["evidence"],
                            "evidence_source": evidence["source_line"],
                        }
                    )
                    resolved_items.append(entry)
                else:
                    gap_reason = (
                        "属热仿真/CAE 专项校核项，静态 2D 图纸与规格书不可替代 FEA 报告，须待热仿真回执闭环"
                        if ("热仿真" in tag or "结温" in snippet)
                        else "当前输入 2D 图纸/规格书未覆盖该受控条款，需补充对应受控图纸或供应商规格书"
                    )
                    entry.update({"status": "OPEN_GAP", "gap_reason": gap_reason})
                    residual_gaps.append(entry)

    coverage_pct = round(100.0 * len(resolved_items) / max(total_tags, 1), 2)
    return {
        "total_review_tags": total_tags,
        "resolved_count": len(resolved_items),
        "residual_gap_count": len(residual_gaps),
        "coverage_pct": coverage_pct,
        "resolved_items": resolved_items,
        "residual_gaps": residual_gaps,
    }


def build_reconciliation_report(
    parsed_2d: Dict[str, Any],
    dfmea_xlsx: Path,
    step_report_path: Path,
) -> Dict[str, Any]:
    """Execute end-to-end 3D STEP + 2D Drawing + DFMEA reconciliation and assemble the report payload.

    :param parsed_2d: Consolidated 2D annotation dictionary from ``parse_drawing_spec_text``.
    :param dfmea_xlsx: Path to the read-only DFMEA Excel workbook.
    :param step_report_path: Path to the read-only step-document-reader ``report.json``.
    """
    dfmea_rows = load_dfmea_rows_readonly(dfmea_xlsx)
    step_report = json.loads(read_text_compat(step_report_path))

    conflict_res = detect_3d_2d_conflicts(parsed_2d, step_report, dfmea_rows)
    review_res = reconcile_dfmea_review_tags(dfmea_rows, parsed_2d)

    return {
        "schema_version": "1.0",
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "inputs": {
            "dfmea_xlsx": str(dfmea_xlsx),
            "step_report_json": str(step_report_path),
            "step_source_name": step_report.get("source", {}).get("name", "unknown"),
            "spec_sources": parsed_2d.get("sources", []),
            "dfmea_row_count": len(dfmea_rows),
        },
        "kpi_summary": {
            "review_tag_total": review_res["total_review_tags"],
            "review_tag_resolved": review_res["resolved_count"],
            "review_tag_residual_gaps": review_res["residual_gap_count"],
            "extraction_reconciliation_coverage_pct": review_res["coverage_pct"],
            "conflict_alert_count": conflict_res["conflict_count"],
            "matched_3d_2d_dims": conflict_res["matched_count"],
            "ambiguous_3d_2d_dims": conflict_res["ambiguous_count"],
            "iso_10110_codes_extracted": parsed_2d["summary_counts"]["iso_10110_codes"],
            "iso_10110_code_types": parsed_2d["summary_counts"]["iso_10110_code_types_present"],
            "ar_coating_specs_extracted": parsed_2d["summary_counts"]["ar_coating_specs"],
            "gbt_fits_extracted": parsed_2d["summary_counts"]["gbt_fits_and_dims"],
            "gbt_gdt_extracted": parsed_2d["summary_counts"]["gbt_gdt_tolerances"],
        },
        "extracted_2d_annotations": parsed_2d,
        "conflict_alerts": conflict_res["conflict_alerts"],
        "matched_3d_2d_dimensions": conflict_res["matched_dimensions"],
        "ambiguous_3d_2d_dimensions": conflict_res["ambiguous_dimensions"],
        "resolved_review_items": review_res["resolved_items"],
        "residual_gaps": review_res["residual_gaps"],
    }


def render_markdown_report(report: Dict[str, Any]) -> str:
    """Render the structured reconciliation dictionary into an audit-ready Chinese Markdown report.

    :param report: Report dictionary produced by ``build_reconciliation_report``.
    """
    kpi = report["kpi_summary"]
    inp = report["inputs"]
    ext = report["extracted_2d_annotations"]

    lines: List[str] = [
        "# 3D STEP + 2D 工程图（ISO 10110 / GB/T 1182）自动对账报告",
        "",
        f"- **生成时间 (UTC)**：`{report['generated_at_utc']}`",
        f"- **DFMEA 台账（只读）**：`{inp['dfmea_xlsx']}`（共 `{inp['dfmea_row_count']}` 条数据行）",
        f"- **STEP 解析源（只读）**：`{inp['step_report_json']}`（`{inp['step_source_name']}`）",
        f"- **2D 图纸/规格来源**：`{', '.join(inp['spec_sources'])}`",
        "",
        "## 1. 对账核心 KPI 汇总",
        "",
        "| 指标 | 实测结果 | 备注 |",
        "|---|---|---|",
        f"| DFMEA `[需复核]` 标签总数 | **{kpi['review_tag_total']}** | 覆盖全部 28 行受控字段 |",
        f"| 已消解 `[需复核]` 条目数 | **{kpi['review_tag_resolved']}** | 均附 2D 图纸/规格证据行号 |",
        f"| 2D 资料消解覆盖率 | **{kpi['extraction_reconciliation_coverage_pct']:.2f}%** | 目标门禁 `≥ 95.0%` |",
        f"| 残余未覆盖 `[需复核]` 缺口 | **{kpi['review_tag_residual_gaps']}** | 须待仿真/试验或补充图纸闭环 |",
        f"| 🔴 3D vs 2D 几何冲突预警 | **{kpi['conflict_alert_count']}** | 标红提示 3D 模型滞后于 2D 图纸 |",
        f"| ISO 10110 光学公差码提取 | **{kpi['iso_10110_codes_extracted']}** 项 | 覆盖码类：`{', '.join(kpi['iso_10110_code_types'])}`；AR 镀膜 `{kpi['ar_coating_specs_extracted']}` 项 |",
        f"| GB/T 1182/1800 机械标注提取 | **{kpi['gbt_fits_extracted']}** 配合 / **{kpi['gbt_gdt_extracted']}** 形位 | 含 Ra 粗糙度与氧化膜厚 |",
        "",
        "## 2. 🔴 3D STEP vs 2D 工程图冲突预警（`conflict_alerts`）",
        "",
    ]

    alerts = report.get("conflict_alerts", [])
    if alerts:
        lines.extend(
            [
                "| 预警编号 | 严重级 | 零件 | 2D 工程图标注 | STEP 实测特征 (mm) | 差值 (mm / μm) | 关联 DFMEA 行 | 整改建议 |",
                "|---|---|---|---|---|---|---|---|",
            ]
        )
        for a in alerts:
            d_mm = a["delta_mm"]
            d_um = a["delta_um"]
            delta_str = (
                f"`{d_mm:+.3f} mm` (`{d_um:+.1f} μm`)"
                if isinstance(d_mm, (int, float))
                else f"`{d_mm} mm` (`{d_um} μm`)"
            )
            rel_str = ", ".join(a.get("related_dfmea_rows", [])) or "-"
            lines.append(
                f"| **{a['alert_id']}** | 🔴 `{a['severity']}` | `{a['part']}` | `{a['dim_2d_raw']}` "
                f"| `{a['step_nearest_mm']}` | {delta_str} | `{rel_str}` | {a['action_required']} |"
            )
    else:
        lines.append("未检测到 3D STEP 与 2D 图纸之间的几何滞后冲突。")

    lines.extend(
        [
            "",
            "## 3. 已提取 2D 工程图受控标注摘要",
            "",
            "### 3.1 ISO 10110 光学公差与宽角 AR 镀膜",
            "",
            "| 类别 | 零件 | 标注值 | 来源行 |",
            "|---|---|---|---|",
        ]
    )
    for d in range(6):
        for item in ext["iso_10110"][f"code_{d}"]:
            lines.append(
                f"| `{item['code']}` | `{item['part']}` | `{item['value']}` | `{item['source']}:L{item['line']}` |"
            )
    for item in ext["iso_10110"]["ar_coating"]:
        lines.append(
            f"| `AR镀膜` | `{item['part']}` | `AOI={item['aoi_deg']:.0f}° {item['metric']}≤{item['limit_pct']}%` | `{item['source']}:L{item['line']}` |"
        )

    lines.extend(
        [
            "",
            "### 3.2 GB/T 1182 / GB/T 1800 配合、形位公差、粗糙度与氧化膜厚",
            "",
            "| 类别 | 零件 | 标注值 | 来源行 |",
            "|---|---|---|---|",
        ]
    )
    for item in ext["gbt_1182_1800"]["fits_and_dims"]:
        lines.append(f"| `配合/尺寸` | `{item['part']}` | `{item['raw']}` | `{item['source']}:L{item['line']}` |")
    for item in ext["gbt_1182_1800"]["gdt_tolerances"]:
        lines.append(f"| `形位公差` | `{item['part']}` | `{item['raw']}` | `{item['source']}:L{item['line']}` |")
    for item in ext["gbt_1182_1800"]["surface_roughness"]:
        lines.append(f"| `表面粗糙度` | `{item['part']}` | `{item['raw']}` | `{item['source']}:L{item['line']}` |")
    for item in ext["gbt_1182_1800"]["coating_thickness"]:
        extra = f" ({item['emissivity']})" if item.get("emissivity") else ""
        lines.append(
            f"| `氧化膜厚` | `{item['part']}` | `{item['thickness']}{extra}` | `{item['source']}:L{item['line']}` |"
        )

    env = ext["materials_and_env"]
    metals = sorted({x["grade"] for x in env["metal_grades"]})
    glasses = sorted({x["grade"] for x in env["glass_grades"]})
    wls = sorted({f"{x['wavelength_nm']} nm" for x in env["laser_wavelength_nm"]})
    safeties = sorted({x["standard_or_class"] for x in env["laser_safety_class"]})
    op_t = sorted({x["raw"] for x in env["operating_temp_c"]})
    st_t = sorted({x["raw"] for x in env["storage_temp_c"]})
    ips = sorted({x["rating"] for x in env["ip_rating"]})
    e595s = sorted({x["clause"] for x in env["outgassing_e595"]})

    lines.extend(
        [
            "",
            "### 3.3 材料与环境规格提取结果",
            "",
            f"- **金属牌号**：`{', '.join(metals) or '未检出'}`",
            f"- **光学玻璃牌号**：`{', '.join(glasses) or '未检出'}`",
            f"- **激光波长**：`{', '.join(wls) or '未检出'}`",
            f"- **激光安全等级/法规**：`{', '.join(safeties) or '未检出'}`",
            f"- **工作温区 / 存储温区**：`{', '.join(op_t) or '未检出'}` / `{', '.join(st_t) or '未检出'}`",
            f"- **IP 防护等级**：`{', '.join(ips) or '未检出'}`",
            f"- **无硅与 ASTM E595 除气条款**：`{', '.join(e595s) or '未检出'}`",
            "",
            f"## 4. ⚠️ 残余未覆盖 `[需复核]` 缺口项（共 {kpi['review_tag_residual_gaps']} 项）",
            "",
        ]
    )

    gaps = report.get("residual_gaps", [])
    if gaps:
        lines.extend(
            [
                "| 编号 | DFMEA 行 | 列 | 原标签 | 条款摘录 | 缺口原因与闭环要求 |",
                "|---|---|---|---|---|---|",
            ]
        )
        for g in gaps:
            snip = g["clause_snippet"].replace("|", "/")
            lines.append(
                f"| `{g['item_id']}` | `{g['row_id']}` | `{g['column']}` | `{g['review_tag']}` | {snip} | {g['gap_reason']} |"
            )
    else:
        lines.append("全部 `[需复核]` 条目均已匹配到 2D 图纸/规格书证据。")

    lines.extend(
        [
            "",
            f"## 5. ✅ 已消解 `[需图纸/规格书复核]` 清单（共 {kpi['review_tag_resolved']} 项）",
            "",
            "| 编号 | DFMEA 行 | 列 | 原标签 | 匹配类别 | 2D 图纸/规格书证据（节选） | 证据出处 |",
            "|---|---|---|---|---|---|---|",
        ]
    )
    for item in report.get("resolved_items", []):
        ev = str(item["matched_evidence"]).replace("|", "/")
        if len(ev) > 72:
            ev = ev[:72] + "…"
        lines.append(
            f"| `{item['item_id']}` | `{item['row_id']}` | `{item['column']}` | `{item['review_tag']}` "
            f"| {item['matched_category']} | {ev} | `{item['evidence_source']}` |"
        )

    return "\n".join(lines) + "\n"


def write_outputs(report: Dict[str, Any], out_json: Optional[Path], out_md: Optional[Path]) -> None:
    """Write structured JSON and/or Markdown reconciliation reports to disk.

    :param report: Report dictionary produced by ``build_reconciliation_report``.
    :param out_json: Optional output path for the JSON report.
    :param out_md: Optional output path for the Markdown report.
    """
    if out_json is not None:
        out_json.parent.mkdir(parents=True, exist_ok=True)
        out_json.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if out_md is not None:
        out_md.parent.mkdir(parents=True, exist_ok=True)
        out_md.write_text(render_markdown_report(report), encoding="utf-8")


def run_self_test(
    dfmea_xlsx: Path,
    step_report_path: Path,
    out_json: Optional[Path],
    out_md: Optional[Path],
) -> int:
    """Run built-in high-fidelity DEMO-LLP-V1 2D drawing reconciliation self-test against real artifacts.

    :param dfmea_xlsx: Path to the real DEMO-LLP-V1 DFMEA Excel workbook (read-only).
    :param step_report_path: Path to the real DEMO-LLP-V1 STEP ``report.json`` (read-only).
    :param out_json: Optional JSON output path (defaults to ``DEFAULT_SELFTEST_JSON``).
    :param out_md: Optional Markdown output path (defaults to ``DEFAULT_SELFTEST_MD``).
    """
    parsed = parse_drawing_spec_text(SAMPLE_DEMO_LLP_V1_DRAWING_SPEC_TEXT, source_name="DEMO_LLP_V1_2D_SelfTest_Spec")
    report = build_reconciliation_report(parsed, dfmea_xlsx, step_report_path)

    target_json = out_json or DEFAULT_SELFTEST_JSON
    target_md = out_md or DEFAULT_SELFTEST_MD
    write_outputs(report, target_json, target_md)

    kpi = report["kpi_summary"]
    alerts = report["conflict_alerts"]

    # 1. Verify all 6 ISO 10110 code categories (0/..5/) + AR coating parsed
    assert len(kpi["iso_10110_code_types"]) == 6, f"Expected all 6 ISO 10110 codes 0/..5/, got {kpi['iso_10110_code_types']}"
    assert kpi["ar_coating_specs_extracted"] >= 2, f"Expected wide-angle AR coating specs, got {kpi['ar_coating_specs_extracted']}"

    # 2. Verify GB/T 1182/1800, materials & env parsed
    sc = parsed["summary_counts"]
    assert sc["gbt_fits_and_dims"] >= 5, f"Expected >=5 GB/T fits/dims, got {sc['gbt_fits_and_dims']}"
    assert sc["gbt_gdt_tolerances"] >= 6, f"Expected >=6 GD&T tolerances, got {sc['gbt_gdt_tolerances']}"
    assert sc["surface_roughness"] >= 3, f"Expected >=3 Ra specs, got {sc['surface_roughness']}"
    assert sc["coating_thickness"] >= 3, f"Expected >=3 anodize thickness specs, got {sc['coating_thickness']}"
    assert sc["metal_grades"] >= 1 and sc["glass_grades"] >= 2, f"Missing material grades: {sc}"
    assert sc["laser_wavelengths"] >= 2 and sc["laser_safety_refs"] >= 2, f"Missing laser/safety specs: {sc}"
    assert len(parsed["materials_and_env"]["operating_temp_c"]) >= 1, "Missing operating temperature range"
    assert len(parsed["materials_and_env"]["storage_temp_c"]) >= 1, "Missing storage temperature range"
    assert sc["temp_ranges"] >= 2 and sc["ip_ratings"] >= 1 and sc["outgassing_e595_clauses"] >= 3, f"Missing env/E595 specs: {sc}"

    # 3. Verify DFMEA reconciliation coverage >= 95%
    assert kpi["review_tag_total"] > 0, "Expected >0 DFMEA review tags"
    assert kpi["extraction_reconciliation_coverage_pct"] >= 95.0, (
        f"Coverage {kpi['extraction_reconciliation_coverage_pct']}% < 95.0%"
    )

    # 4. Verify 3D vs 2D conflict alerts caught core lag dimensions (φ6.06 vs 6.0 and φ4.70 vs 3.5)
    has_606_conflict = any(
        ("透镜整形托" in a["part"] or "透镜鲍威尔托" in a["part"]) and a["dim_2d_mm"] == 6.06 and a["step_nearest_mm"] == 6.0 for a in alerts
    )
    has_470_conflict = any(
        "LD压环" in a["part"] and a["dim_2d_mm"] == 4.7 and a["step_nearest_mm"] == 3.5 for a in alerts
    )
    assert has_606_conflict, f"Failed to detect 3D/2D conflict φ6.06 vs 6.0 mm in {alerts}"
    assert has_470_conflict, f"Failed to detect 3D/2D conflict φ4.70 vs 3.5 mm in {alerts}"

    summary_out = {
        "self_test": "PASS",
        "kpi_summary": kpi,
        "conflict_alerts_brief": [
            {
                "alert_id": a["alert_id"],
                "severity": a["severity"],
                "part": a["part"],
                "dim_2d": a["dim_2d_raw"],
                "step_mm": a["step_nearest_mm"],
                "delta_mm": a["delta_mm"],
            }
            for a in alerts
        ],
        "residual_gap_ids": [g["item_id"] + ":" + g["row_id"] + ":" + g["review_tag"] for g in report["residual_gaps"]],
        "outputs": {
            "json": str(target_json),
            "markdown": str(target_md),
        },
    }
    print(json.dumps(summary_out, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    """CLI entry point for the 3D STEP + 2D Drawing Reconciliation Engine."""
    parser = argparse.ArgumentParser(
        description="3D STEP + 2D Engineering Drawing (ISO 10110 / GB/T 1182) Automated Reconciliation Engine"
    )
    parser.add_argument("--spec-text", nargs="*", help="2D drawing OCR/text/Markdown spec file(s)")
    parser.add_argument("--pdf", nargs="*", help="Optional 2D engineering drawing PDF file(s) for text extraction")
    parser.add_argument("--json", help="Optional pre-parsed 2D drawing annotations JSON file")
    parser.add_argument("--dfmea-xlsx", help="Target 5th-Ed DFMEA .xlsx workbook (read-only)")
    parser.add_argument("--step-report", help="Target step-document-reader report.json (read-only)")
    parser.add_argument("--out-json", help="Output path for structured JSON reconciliation report")
    parser.add_argument("--out-md", help="Output path for Markdown reconciliation report")
    parser.add_argument(
        "--self-test",
        action="store_true",
        help="Run built-in high-fidelity DEMO-LLP-V1 2D drawing reconciliation self-test against real artifacts",
    )
    args = parser.parse_args()

    out_json = Path(args.out_json) if args.out_json else None
    out_md = Path(args.out_md) if args.out_md else None

    if args.self_test:
        dfmea_path = Path(args.dfmea_xlsx) if args.dfmea_xlsx else DEFAULT_DFMEA_XLSX
        step_path = Path(args.step_report) if args.step_report else DEFAULT_STEP_REPORT
        missing = [str(p) for p in (dfmea_path, step_path) if not p.is_file()]
        if missing:
            print(
                f"ERROR: --self-test requires external fixtures ({missing}). "
                "When skill/ is installed standalone without parent examples/, pass --dfmea-xlsx and --step-report.",
                file=sys.stderr,
            )
            return 2
        if out_json or out_md:
            script_dir_str = str(Path(__file__).resolve().parent)
            if script_dir_str not in sys.path:
                sys.path.insert(0, script_dir_str)
            import validate_dfmea_5th as val5
            prot_st = [dfmea_path, step_path]
            if out_json:
                val5.ensure_distinct_paths(out_json, prot_st, label="--out-json")
            if out_md:
                val5.ensure_distinct_paths(out_md, [*prot_st, *([out_json] if out_json else [])], label="--out-md")
        return run_self_test(dfmea_path, step_path, out_json, out_md)

    parsed_parts: List[Dict[str, Any]] = []
    if args.json:
        raw_json = json.loads(read_text_compat(Path(args.json)))
        if "iso_10110" in raw_json and "gbt_1182_1800" in raw_json:
            parsed_parts.append(raw_json)
        elif "raw_text" in raw_json:
            parsed_parts.append(parse_drawing_spec_text(str(raw_json["raw_text"]), source_name=Path(args.json).name))
        else:
            parser.error("--json must contain either parsed annotation sections or a 'raw_text' field")

    for tp in args.spec_text or []:
        p = Path(tp)
        parsed_parts.append(parse_drawing_spec_text(read_text_compat(p), source_name=p.name))

    for pp in args.pdf or []:
        p = Path(pp)
        parsed_parts.append(parse_drawing_spec_text(extract_text_from_pdf(p), source_name=p.name))

    if not parsed_parts:
        parser.error("Provide --self-test, or at least one of --spec-text / --pdf / --json")

    merged_2d = merge_parsed_specs(parsed_parts)

    protected_inputs: List[Path] = []
    if args.json:
        protected_inputs.append(Path(args.json))
    for tp in args.spec_text or []:
        protected_inputs.append(Path(tp))
    for pp in args.pdf or []:
        protected_inputs.append(Path(pp))
    if args.dfmea_xlsx:
        protected_inputs.append(Path(args.dfmea_xlsx))
    if args.step_report:
        protected_inputs.append(Path(args.step_report))
    if out_json or out_md:
        script_dir_str = str(Path(__file__).resolve().parent)
        if script_dir_str not in sys.path:
            sys.path.insert(0, script_dir_str)
        import validate_dfmea_5th as val5
        if out_json:
            val5.ensure_distinct_paths(out_json, protected_inputs, label="--out-json")
        if out_md:
            md_prot = list(protected_inputs)
            if out_json:
                md_prot.append(out_json)
            val5.ensure_distinct_paths(out_md, md_prot, label="--out-md")

    if args.dfmea_xlsx and args.step_report:
        report = build_reconciliation_report(merged_2d, Path(args.dfmea_xlsx), Path(args.step_report))
        write_outputs(report, out_json, out_md)
        if not out_json and not out_md:
            print(json.dumps(report["kpi_summary"], ensure_ascii=False, indent=2))
        else:
            print(
                f"RECONCILIATION COMPLETE: coverage={report['kpi_summary']['extraction_reconciliation_coverage_pct']}%, "
                f"conflicts={report['kpi_summary']['conflict_alert_count']}, "
                f"residual_gaps={report['kpi_summary']['review_tag_residual_gaps']}"
            )
        return 0

    # Parse-only mode when DFMEA/STEP paths are not both supplied
    if out_md is not None:
        parser.error("--out-md requires both --dfmea-xlsx and --step-report (parse-only mode supports --out-json only)")
    if out_json:
        out_json.parent.mkdir(parents=True, exist_ok=True)
        out_json.write_text(json.dumps(merged_2d, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    else:
        print(json.dumps(merged_2d["summary_counts"], ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
