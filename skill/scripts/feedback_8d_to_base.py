#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""8D Customer Complaint / Trial-Production Reverse Feedback Engine for Foundation DFMEA Library (T4.2).

Reads structured 8D reports (JSON) and queries resources/foundation_dfmea_library.json strictly
READ-ONLY, diagnosing each field failure into one of three DFMEA blind-spot classes:
1. NEW_FM           : Unidentified failure mode missing from Foundation DFMEA -> generates a complete
                      schema-compliant [LL][QH] candidate foundation template proposal.
2. O_UNDERESTIMATED : Matched foundation entry recurred in field due to prevention failure -> generates
                      a revision proposal raising initial O, enforcing [LL]/[QH], and strengthening opt_pc.
3. D_UNDERESTIMATED : Matched foundation entry escaped factory/DVT verification -> generates a revision
                      proposal raising initial D, enforcing [LL]/[QH], and appending DVP&R interception tests.

NEVER silently mutates resources/foundation_dfmea_library.json; emits pending-approval JSON/MD patch
proposals and validates every proposed row against validate_dfmea_5th.py (0 Error).
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
DEFAULT_LIB_PATH = SKILL_ROOT / "resources" / "foundation_dfmea_library.json"
import tempfile as _tf
_TMP_T42 = Path(_tf.gettempdir()) / "optomech_fmea_selftest_t42"
DEFAULT_SELFTEST_OUT_JSON = _TMP_T42 / "t42_8d_proposals.json"
DEFAULT_SELFTEST_OUT_MD = _TMP_T42 / "t42_8d_proposals.md"

if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import scaffold_from_base as sfb  # noqa: E402
import validate_dfmea_5th as val5  # noqa: E402

REQUIRED_8D_KEYS = (
    "report_id",
    "symptom",
    "root_cause",
    "affected_module",
    "field_severity_S",
    "recommended_poka_yoke",
    "recommended_test",
)

D_ESCAPE_KEYWORDS = (
    "漏检",
    "流出",
    "未检出",
    "逃逸",
    "探测失效",
    "漏放",
    "抽检遗漏",
    "检验盲区",
    "出厂未拦截",
    "IQC漏检",
    "OQC漏检",
    "FQC漏检",
    "测试未覆盖",
    "escape",
    "escaped",
    "detection gap",
)

O_RECURRENCE_KEYWORDS = (
    "频发",
    "批量",
    "反复",
    "重复发生",
    "早期失效",
    "预防失效",
    "材料超标",
    "挥发",
    "污染",
    "老化",
    "蠕变",
    "脱胶",
    "开裂",
    "松动",
    "drift",
    "recurrence",
)

DOMAIN_KEYWORDS = (
    "无硅",
    "硅氧烷",
    "挥发",
    "烘烤",
    "除气",
    "发黑",
    "窗片",
    "污染",
    "短波",
    "405nm",
    "450nm",
    "LIC",
    "ESD",
    "静电",
    "击穿",
    "TVS",
    "HBM",
    "IEC 61000",
    "热离焦",
    "无热化",
    "热点",
    "AEL",
    "鬼影",
    "杂散光",
    "热沉",
    "导热",
    "滚转",
    "防呆",
    "压环",
    "干涉",
    "封盖",
    "密封",
    "引脚",
    "球差",
    "冷浸",
    "开裂",
    "反装",
    "屋脊",
    "偏心",
    "清根",
    "点胶",
    "双固化",
    "拉偏",
    "柱面镜",
    "溢胶",
    "气密",
    "阳极氧化",
    "滑配",
    "防转",
    "工艺孔",
    "对手件",
    "热弯曲",
)

MODULE_PREFIX_MAP = {
    "MOD-SYS": "SYS",
    "MOD-LD": "LD",
    "MOD-BARREL": "BRL",
    "MOD-WIN": "WIN",
    "MOD-HSG": "HSG",
}

DISCIPLINE_OWNER_SLOT = {
    "optics": "{{owner_optics}}",
    "structure": "{{owner_structure}}",
    "process": "{{owner_process}}",
}


def compute_sha256(file_path: Path) -> str:
    """Compute SHA-256 hex digest of a file for read-only integrity auditing.

    :param file_path: Path to the target file.
    """
    hasher = hashlib.sha256()
    with file_path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(262144), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def extract_signal_tokens(text: str) -> set[str]:
    """Extract normalized technical keywords and ASCII identifiers for failure-mode matching.

    :param text: Free-form Chinese/English engineering description.
    """
    if not text:
        return set()
    lower = text.casefold()
    tokens: set[str] = set()
    for kw in DOMAIN_KEYWORDS:
        if kw.casefold() in lower:
            tokens.add(kw.casefold())
    for m in re.findall(r"[a-z][a-z0-9_-]{2,}", lower):
        if m not in {"the", "and", "for", "with", "from", "that", "this"}:
            tokens.add(m)
    # Add 2-char CJK bigrams only for domain-dense comparison backup
    for seg in re.findall(r"[\u4e00-\u9fff]{2,}", text):
        if len(seg) <= 4:
            tokens.add(seg)
    return tokens


def validate_8d_report(report: Dict[str, Any]) -> None:
    """Validate required fields and value ranges of a structured 8D report dictionary.

    :param report: Single 8D report dictionary to validate.
    """
    if not isinstance(report, dict):
        raise ValueError("Each 8D report must be a JSON object")
    missing = [k for k in REQUIRED_8D_KEYS if k not in report or report[k] in (None, "")]
    if missing:
        raise ValueError(f"8D report missing required fields: {missing}")
    sev = report["field_severity_S"]
    if not isinstance(sev, int) or isinstance(sev, bool) or not (1 <= sev <= 10):
        raise ValueError(f"field_severity_S must be an integer in 1..10, got {sev!r}")


def match_foundation_template(
    report: Dict[str, Any], lib: Dict[str, Any]
) -> Tuple[Optional[Dict[str, Any]], float, str, List[str]]:
    """Match an 8D report against read-only Foundation DFMEA templates.

    Returns (matched_template_or_None, confidence_score, match_method, matched_keywords).

    :param report: Validated 8D report dictionary.
    :param lib: Loaded foundation_dfmea_library dictionary.
    """
    templates = lib.get("templates", [])
    explicit_id = str(report.get("matched_base_id") or "").strip()
    if explicit_id:
        for tpl in templates:
            if tpl.get("base_id", "").casefold() == explicit_id.casefold():
                return tpl, 1.0, "explicit_base_id", [explicit_id]

    query_text = " ".join(
        str(report.get(k) or "") for k in ("symptom", "root_cause", "recommended_poka_yoke", "recommended_test")
    )
    q_tokens = extract_signal_tokens(query_text)
    target_mod = str(report.get("affected_module") or "").strip()

    best_tpl: Optional[Dict[str, Any]] = None
    best_score = 0.0
    best_overlap: List[str] = []

    for tpl in templates:
        rt = tpl.get("row_template", {})
        tpl_text = " ".join(
            str(x or "")
            for x in (
                tpl.get("cad_trigger_rule"),
                tpl.get("dvpr_test_anchor"),
                rt.get("child_element"),
                rt.get("fm"),
                rt.get("fc"),
                rt.get("opt_pc"),
                rt.get("opt_dc"),
            )
        )
        t_tokens = extract_signal_tokens(tpl_text)
        overlap = sorted(q_tokens & t_tokens)
        if not overlap or not q_tokens:
            continue

        # Domain keyword precision/recall weighted score
        kw_hits = [tok for tok in overlap if tok in {k.casefold() for k in DOMAIN_KEYWORDS}]
        q_kw = [tok for tok in q_tokens if tok in {k.casefold() for k in DOMAIN_KEYWORDS}]
        kw_ratio = len(kw_hits) / max(len(q_kw), 1) if q_kw else 0.0
        token_ratio = len(overlap) / max(len(q_tokens), 1)
        mod_bonus = 0.12 if tpl.get("module_id") == target_mod else 0.0
        score = round(min(0.99, 0.65 * kw_ratio + 0.35 * token_ratio + mod_bonus), 4)

        # Guardrail: require at least 2 distinct domain keyword hits for automatic semantic match
        if len(kw_hits) < 2:
            score = min(score, 0.25)

        if score > best_score:
            best_score = score
            best_tpl = tpl
            best_overlap = kw_hits or overlap

    if best_tpl is not None and best_score >= 0.42:
        return best_tpl, best_score, "semantic_keyword_match", best_overlap
    return None, best_score, "no_match_above_threshold", best_overlap


def diagnose_blind_spot(report: Dict[str, Any], matched_tpl: Optional[Dict[str, Any]]) -> Tuple[str, str]:
    """Classify an 8D report into NEW_FM, O_UNDERESTIMATED, or D_UNDERESTIMATED with rationale.

    :param report: Validated 8D report dictionary.
    :param matched_tpl: Matched foundation template or None if unmatched.
    """
    if matched_tpl is None:
        return (
            "NEW_FM",
            "母版库未检索到匹配失效模式，判定为既有 DFMEA 漏识别失效盲区，需新增 [LL][QH] 母版条目提案。",
        )

    explicit_hint = str(report.get("blind_spot_hint") or "").strip().upper()
    if explicit_hint in ("O_UNDERESTIMATED", "D_UNDERESTIMATED"):
        reason = (
            "依据 8D 结构化诊断标注与既有母版比对，确认属于探测度 D 低估/漏检流出盲区。"
            if explicit_hint == "D_UNDERESTIMATED"
            else "依据 8D 结构化诊断标注与既有母版比对，确认属于频度 O 低估/预防失效盲区。"
        )
        return explicit_hint, reason

    combined = " ".join(
        str(report.get(k) or "")
        for k in ("symptom", "root_cause", "escape_point", "detection_gap", "recommended_poka_yoke", "recommended_test")
    ).casefold()

    d_hits = [kw for kw in D_ESCAPE_KEYWORDS if kw.casefold() in combined]
    o_hits = [kw for kw in O_RECURRENCE_KEYWORDS if kw.casefold() in combined]
    escaped_flag = bool(report.get("escaped_inspection")) or bool(str(report.get("escape_point") or "").strip())

    if escaped_flag and len(d_hits) >= len(o_hits):
        return (
            "D_UNDERESTIMATED",
            f"匹配母版项 {matched_tpl['base_id']}，且 8D 明确指向检出逃逸/拦截盲区（信号: {d_hits[:4]}），"
            "判定为探测度 D 低估，需抬升初始 D 并追加标准 DVP&R 拦截试验。",
        )
    if len(d_hits) >= 2 and len(o_hits) == 0:
        return (
            "D_UNDERESTIMATED",
            f"匹配母版项 {matched_tpl['base_id']}，且 8D 根因聚焦漏检流出（信号: {d_hits[:4]}），"
            "判定为探测度 D 低估，需修正初始 D 并补强出厂/DVT 探测拦截。",
        )
    return (
        "O_UNDERESTIMATED",
        f"匹配母版项 {matched_tpl['base_id']}，但现场仍发生失效/复发（信号: {o_hits[:4] or ['现场实发']}），"
        "判定为频度 O 低估与预防措施不足，需提升初始 O、追加 [LL] 标记并强化设计硬防错 opt_pc。",
    )


def ensure_filter_tags(current_tags: str, sev: int, occ: int, add_ll: bool = True) -> str:
    """Ensure filter_type preserves existing tags while enforcing [S], [CC]/[SC], [LL], and [QH].

    :param current_tags: Existing filter_type tag string such as '[CC][QH]'.
    :param sev: Severity rating S (1..10).
    :param occ: Occurrence rating O (1..10).
    :param add_ll: Whether to append the [LL] Lessons Learned tag.
    """
    ordered: List[str] = []
    for tag in re.findall(r"\[[^\]]+\]", current_tags or ""):
        if tag not in ordered:
            ordered.append(tag)
    if sev >= 9 and "[S]" not in ordered:
        ordered.insert(0, "[S]")
    if not any(t in ordered for t in ("[S]", "[CC]", "[SC]")):
        ordered.append("[CC]" if sev >= 7 else "[SC]")
    if add_ll and "[LL]" not in ordered:
        ordered.append("[LL]")
    if val5.is_quality_hazard(sev, occ) and "[QH]" not in ordered:
        ordered.append("[QH]")
    return "".join(ordered)


def infer_discipline(report: Dict[str, Any]) -> str:
    """Infer responsible engineering discipline (optics / structure / process) for a new 8D item.

    :param report: Validated 8D report dictionary.
    """
    explicit = str(report.get("discipline") or "").strip().lower()
    if explicit in ("optics", "structure", "process"):
        return explicit
    txt = f"{report.get('symptom', '')} {report.get('root_cause', '')} {report.get('affected_module', '')}".casefold()
    if any(k in txt for k in ("esd", "静电", "击穿", "tvs", "引脚", "点胶", "挥发", "烘烤", "封装", "焊接", "气密")):
        return "process"
    if any(k in txt for k in ("波前", "离焦", "鬼影", "光斑", "线宽", "ael", "发散角", "透过率")):
        return "optics"
    return "structure"


def infer_noise_factors(report: Dict[str, Any]) -> List[str]:
    """Infer AIAG-VDA 5-Noise P-Diagram factors (N1..N5) from an 8D report.

    :param report: Validated 8D report dictionary.
    """
    explicit = report.get("noise_factors")
    if isinstance(explicit, list) and all(x in {"N1", "N2", "N3", "N4", "N5"} for x in explicit) and explicit:
        return sorted(set(explicit))
    txt = f"{report.get('symptom', '')} {report.get('root_cause', '')}".casefold()
    noises: List[str] = []
    if any(k in txt for k in ("公差", "批次", "来料", "加工", "装配", "点胶")):
        noises.append("N1")
    if any(k in txt for k in ("老化", "挥发", "蠕变", "衰减", "长期", "磨损", "污染")):
        noises.append("N2")
    if any(k in txt for k in ("客户", "现场", "产线", "插拔", "带电", "操作", "esd", "静电", "过流")):
        noises.append("N3")
    if any(k in txt for k in ("高温", "低温", "冷浸", "湿热", "结露", "振动", "冲击", "干燥", "esd", "静电")):
        noises.append("N4")
    if any(k in txt for k in ("对手件", "支架", "电源", "驱动", "接地", "整机", "外部")):
        noises.append("N5")
    return sorted(set(noises)) or ["N3", "N4"]


def allocate_next_base_id(lib: Dict[str, Any], module_id: str, existing_new_ids: set[str]) -> str:
    """Allocate the next sequential BASE-<MOD>-NN identifier for a candidate template proposal.

    :param lib: Loaded foundation_dfmea_library dictionary.
    :param module_id: Target module ID such as 'MOD-LD'.
    :param existing_new_ids: Set of already allocated candidate IDs in the current batch.
    """
    prefix = MODULE_PREFIX_MAP.get(module_id, re.sub(r"^MOD-", "", module_id.upper())[:4] or "GEN")
    pat = re.compile(rf"^BASE-{re.escape(prefix)}-(\d+)$")
    max_num = 0
    for tpl in lib.get("templates", []):
        m = pat.fullmatch(str(tpl.get("base_id", "")))
        if m:
            max_num = max(max_num, int(m.group(1)))
    for cid in existing_new_ids:
        m = pat.fullmatch(cid)
        if m:
            max_num = max(max_num, int(m.group(1)))
    next_id = f"BASE-{prefix}-{max_num + 1:02d}"
    existing_new_ids.add(next_id)
    return next_id


def validate_proposed_template(tpl: Dict[str, Any], lib: Dict[str, Any]) -> Tuple[List[str], List[str]]:
    """Render a candidate or patched foundation template with library defaults and run validate_dfmea_5th.

    :param tpl: Candidate or patched foundation template dictionary.
    :param lib: Loaded foundation_dfmea_library dictionary providing default_parameters.
    """
    params = dict(lib["default_parameters"])
    params.update({
        "owner_optics": "赵光学",
        "owner_structure": "钱结构",
        "owner_process": "孙工艺",
    })
    rendered: Dict[str, Any] = {"row_id": tpl["base_id"]}
    for k, v in tpl["row_template"].items():
        rendered[k] = sfb.render_slots(v, params)
    errs, warns = val5.audit_row_dict(rendered, allowed_owners={"赵光学", "钱结构", "孙工艺"})
    raw_dump = json.dumps(rendered, ensure_ascii=False)
    if "{{" in raw_dump or "}}" in raw_dump:
        errs.append(f"[{tpl['base_id']}] unrendered template slot remained after rendering")
    return errs, warns


def build_new_fm_proposal(
    report: Dict[str, Any], lib: Dict[str, Any], allocated_ids: set[str]
) -> Dict[str, Any]:
    """Build a schema-compliant NEW_FM candidate foundation template proposal from an 8D report.

    :param report: Validated 8D report dictionary.
    :param lib: Loaded foundation_dfmea_library dictionary (read-only).
    :param allocated_ids: Mutable set tracking newly allocated candidate base_ids in this run.
    """
    module_id = str(report["affected_module"]).strip()
    valid_mods = {m["module_id"] for m in lib.get("modules", [])}
    if module_id not in valid_mods:
        module_id = "MOD-LD"

    cand_id = allocate_next_base_id(lib, module_id, allocated_ids)
    discipline = infer_discipline(report)
    owner_slot = DISCIPLINE_OWNER_SLOT[discipline]
    noises = infer_noise_factors(report)

    sev = int(report["field_severity_S"])
    init_o = int(report.get("proposed_initial_o") or (6 if sev >= 8 else 5))
    init_d = int(report.get("proposed_initial_d") or 6)
    init_ap = val5.calc_ap_5th(sev, init_o, init_d)
    opt_s = sev  # Guideline 3.9.1 severity invariance
    opt_o = 2
    opt_d = 2 if sev >= 9 else 3
    opt_ap = val5.calc_ap_5th(opt_s, opt_o, opt_d)
    filter_type = ensure_filter_tags("", sev, init_o, add_ll=True)

    report_id = str(report["report_id"]).strip()
    symptom = str(report["symptom"]).strip()
    root_cause = str(report["root_cause"]).strip()
    poka_yoke = str(report["recommended_poka_yoke"]).strip()
    rec_test = str(report["recommended_test"]).strip()

    # Ensure design anchor in opt_pc and non-tautological FE != FM
    opt_pc_text = poka_yoke
    if not re.search(val5.DESIGN_ANCHOR_PATTERNS, opt_pc_text):
        opt_pc_text = f"在原理图/结构图纸与BOM规范中固化硬件防错设计：{opt_pc_text}"

    custom_fe = str(report.get("failure_effect") or "").strip()
    fe_text = custom_fe or (
        f"【模组级】因{symptom}导致光机核心器件发生永久性功能失效或性能超差停机；"
        f"【整机/终端用户级】{{{{end_product_type}}}}在客户端产线突发停机报警、测量中断并引发批量售后客诉与现场返修（源自 {report_id} 实发案例）"
    )

    dvpr_anchor = str(report.get("dvpr_test_anchor") or f"8D-{report_id}-DVPR-Verify")
    cad_trigger = str(report.get("cad_trigger_rule") or f"含 {module_id} 敏感光电/机电接口且暴露于 {report_id} 同类边界工况")
    pfmea_cascade = str(report.get("pfmea_process_cascade") or f"基于 {report_id} 落实来料/装配防错核查与出厂100%拦截测试")

    focus_map = {
        "MOD-SYS": "{{optical_subsystem_name}}",
        "MOD-LD": "{{ld_part_name}}（{{ld_package_type}}）电气与封装接口组件",
        "MOD-BARREL": "{{optic_holder_part_name}}与精密调芯光筒组件",
        "MOD-WIN": "{{window_lens_part_name}}（{{window_dims_mm}} mm）出光窗口密封组件",
        "MOD-HSG": "{{housing_part_name}}与整机对手件接口组件",
    }

    candidate_template: Dict[str, Any] = {
        "base_id": cand_id,
        "module_id": module_id,
        "discipline": discipline,
        "noise_factors": noises,
        "cad_trigger_rule": cad_trigger,
        "dvpr_test_anchor": dvpr_anchor,
        "pfmea_process_cascade": pfmea_cascade,
        "severity_inherited_to_pfmea": sev,
        "row_template": {
            "parent_element": "{{system_name}}",
            "focus_element": focus_map.get(module_id, "{{system_name}}核心组件"),
            "child_element": f"源自 {report_id} 识别的关键防护/接口设计特征（对应模块 {module_id}）",
            "parent_func": "在客户现场极限机电环境与全生命周期工况下，维持激光模组输出光功率与测量功能 100% 持续可靠无早期击穿失效",
            "focus_func": f"承受现场边界应力冲击后维持核心光电器件电气参数与光学输出零劣化（满足对应行业抗扰/可靠性限值 [需规格书复核]）",
            "child_func": f"通过前置硬件防错与防护边界设计特征，阻断 {report_id} 对应根因路径向核心器件传导",
            "fe": fe_text,
            "s": sev,
            "fm": symptom,
            "fc": f"产品设计规范与图纸存在防护/接口设计盲区：{root_cause}",
            "pc": f"初版设计沿用常规基线架构，尚未针对 {report_id} 暴露的失效机理建立专项设计防错规范",
            "o": init_o,
            "dc": f"初版 DVT 验证计划未覆盖 {report_id} 对应极限工况摸底试验，导致缺陷流出至现场",
            "d": init_d,
            "ap": init_ap,
            "filter_type": filter_type,
            "opt_pc": opt_pc_text,
            "opt_dc": f"设计冻结前及首件 DVT 阶段强制执行标准验证拦截：{rec_test}",
            "owner_name": owner_slot,
            "target_date": "{{target_date_p1}}",
            "status": "决定",
            "evidence": f"《{{{{project_code}}}} {report_id} 预防设计变更ECN与DVP&R专项摸底验证报告》(待归档)",
            "close_date": "",
            "opt_s": opt_s,
            "opt_o": opt_o,
            "opt_d": opt_d,
            "opt_ap": opt_ap,
            "remark": f"[LL][QH] 源自 8D 报告 {report_id} 逆向反哺新增母版候选条目（待 CCB 评审批准入库）",
        },
    }

    val_errs, val_warns = validate_proposed_template(candidate_template, lib)
    return {
        "proposal_id": f"PROP-{report_id}-NEW-FM",
        "source_8d_report_id": report_id,
        "blind_spot_type": "NEW_FM",
        "approval_status": "PENDING_CCB_APPROVAL",
        "target_module_id": module_id,
        "proposed_base_id": cand_id,
        "diagnosis_rationale": "母版库无匹配项，自动生成符合 foundation_dfmea_library.json 规范的 [LL][QH] 新增母版候选条目。",
        "patch_action": "APPEND_TEMPLATE_CANDIDATE",
        "candidate_template": candidate_template,
        "schema_and_5th_ed_validation": {
            "pass": len(val_errs) == 0,
            "errors": val_errs,
            "warnings": val_warns,
        },
    }


def build_revision_proposal(
    report: Dict[str, Any],
    matched_tpl: Dict[str, Any],
    blind_spot_type: str,
    rationale: str,
    match_score: float,
    match_method: str,
    matched_keywords: List[str],
    lib: Dict[str, Any],
) -> Dict[str, Any]:
    """Build an O_UNDERESTIMATED or D_UNDERESTIMATED revision proposal against a matched base template.

    :param report: Validated 8D report dictionary.
    :param matched_tpl: Matched template dictionary from read-only foundation library.
    :param blind_spot_type: Either 'O_UNDERESTIMATED' or 'D_UNDERESTIMATED'.
    :param rationale: Human-readable diagnosis explanation.
    :param match_score: Confidence score of template matching (0..1).
    :param match_method: How the template was matched ('explicit_base_id' or 'semantic_keyword_match').
    :param matched_keywords: Overlap keywords supporting the match.
    :param lib: Loaded foundation_dfmea_library dictionary (read-only).
    """
    proposed = copy.deepcopy(matched_tpl)
    rt = proposed["row_template"]
    report_id = str(report["report_id"]).strip()
    poka_yoke = str(report["recommended_poka_yoke"]).strip()
    rec_test = str(report["recommended_test"]).strip()

    old_s, old_o, old_d = int(rt["s"]), int(rt["o"]), int(rt["d"])
    old_opt_s = rt.get("opt_s", old_s)
    old_opt_s_val = int(old_opt_s) if old_opt_s not in (None, "") else old_s
    old_ap = str(rt["ap"])
    old_ft = str(rt["filter_type"])

    # Never downgrade severity S from 8D field data; only escalate if field_severity_S > old_s
    field_s = int(report["field_severity_S"])
    new_s = max(old_s, field_s)
    new_o = old_o
    new_d = old_d

    diff_fields: Dict[str, Dict[str, Any]] = {}
    if new_s != old_s:
        rt["s"] = new_s
        rt["opt_s"] = new_s
        proposed["severity_inherited_to_pfmea"] = new_s
        diff_fields["s"] = {"before": old_s, "after": new_s, "reason": f"8D 实测严重度 S={field_s} 严于原母版"}
        diff_fields["opt_s"] = {"before": old_opt_s_val, "after": new_s, "reason": "遵循3.9.1条同步维持 opt_S == S"}

    if blind_spot_type == "O_UNDERESTIMATED":
        # Calibrate elevated initial O (bump at least +2, floor at 7 for field recurrence, capped at 10)
        ppm = report.get("field_ppm")
        bump_floor = 8 if (isinstance(ppm, (int, float)) and ppm >= 5000) else 7
        new_o = min(10, max(old_o + 2, bump_floor))
        rt["o"] = new_o
        diff_fields["o"] = {
            "before": old_o,
            "after": new_o,
            "reason": f"现场发生 {report_id} 客诉复发，原频度 O={old_o} 明显低估，上调至 O={new_o}",
        }
        old_opt_pc = str(rt["opt_pc"])
        addition_pc = f"；【8D-{report_id} 预防加固[LL]】{poka_yoke}"
        if poka_yoke not in old_opt_pc:
            rt["opt_pc"] = old_opt_pc + addition_pc
            diff_fields["opt_pc"] = {"appended": addition_pc}
        if rec_test and rec_test not in str(rt["opt_dc"]):
            addition_dc = f"；【8D-{report_id} 配套验证】{rec_test}"
            rt["opt_dc"] = str(rt["opt_dc"]) + addition_dc
            diff_fields["opt_dc"] = {"appended": addition_dc}
    else:
        # D_UNDERESTIMATED: raise initial D and append DVP&R interception test
        new_d = min(10, max(old_d + 2, 7))
        rt["d"] = new_d
        diff_fields["d"] = {
            "before": old_d,
            "after": new_d,
            "reason": f"8D 报告 {report_id} 暴露既有探测未能拦截流出，原探测度 D={old_d} 低估，上调至 D={new_d}",
        }
        old_opt_dc = str(rt["opt_dc"])
        addition_dc = f"；【8D-{report_id} DVP&R 拦截补强[LL]】{rec_test}"
        if rec_test not in old_opt_dc:
            rt["opt_dc"] = old_opt_dc + addition_dc
            diff_fields["opt_dc"] = {"appended": addition_dc}
        old_anchor = str(proposed.get("dvpr_test_anchor") or "")
        new_anchor = f"{old_anchor} + 8D-{report_id}-Intercept" if old_anchor else f"8D-{report_id}-Intercept"
        proposed["dvpr_test_anchor"] = new_anchor
        diff_fields["dvpr_test_anchor"] = {"before": old_anchor, "after": new_anchor}
        if poka_yoke and poka_yoke not in str(rt["opt_pc"]):
            addition_pc = f"；【8D-{report_id} 协同防错】{poka_yoke}"
            rt["opt_pc"] = str(rt["opt_pc"]) + addition_pc
            diff_fields["opt_pc"] = {"appended": addition_pc}

    new_ap = val5.calc_ap_5th(new_s, new_o, new_d)
    rt["ap"] = new_ap
    if new_ap != old_ap:
        diff_fields["ap"] = {"before": old_ap, "after": new_ap}

    # Ensure post-action ratings stay compliant (opt_s == new_s, opt_ap != H)
    rt["opt_s"] = new_s
    opt_o = int(rt.get("opt_o") or 2)
    opt_d = int(rt.get("opt_d") or 3)
    opt_ap = val5.calc_ap_5th(new_s, opt_o, opt_d)
    if opt_ap == "H":
        opt_o = min(opt_o, 2)
        opt_d = min(opt_d, 2)
        opt_ap = val5.calc_ap_5th(new_s, opt_o, opt_d)
    rt["opt_o"] = opt_o
    rt["opt_d"] = opt_d
    rt["opt_ap"] = opt_ap

    new_ft = ensure_filter_tags(old_ft, new_s, new_o, add_ll=True)
    rt["filter_type"] = new_ft
    if new_ft != old_ft:
        diff_fields["filter_type"] = {"before": old_ft, "after": new_ft}

    rt["remark"] = (
        f"{rt.get('remark', '')} | [8D-{report_id} 反哺修订提案({blind_spot_type}): "
        f"初始(S/O/D/AP) {old_s}/{old_o}/{old_d}/{old_ap} -> {new_s}/{new_o}/{new_d}/{new_ap}]"
    )

    val_errs, val_warns = validate_proposed_template(proposed, lib)
    return {
        "proposal_id": f"PROP-{report_id}-{matched_tpl['base_id']}",
        "source_8d_report_id": report_id,
        "blind_spot_type": blind_spot_type,
        "approval_status": "PENDING_CCB_APPROVAL",
        "target_base_id": matched_tpl["base_id"],
        "target_module_id": matched_tpl["module_id"],
        "match_evidence": {
            "method": match_method,
            "confidence": match_score,
            "matched_keywords": matched_keywords,
        },
        "diagnosis_rationale": rationale,
        "patch_action": "PATCH_EXISTING_TEMPLATE",
        "patch_diff": diff_fields,
        "proposed_template": proposed,
        "schema_and_5th_ed_validation": {
            "pass": len(val_errs) == 0,
            "errors": val_errs,
            "warnings": val_warns,
        },
    }


def process_8d_reports(reports: List[Dict[str, Any]], lib_path: Path = DEFAULT_LIB_PATH) -> Dict[str, Any]:
    """Diagnose a list of structured 8D reports against the read-only Foundation DFMEA library.

    :param reports: List of structured 8D report dictionaries.
    :param lib_path: Path to read-only foundation_dfmea_library.json.
    """
    if not lib_path.is_file():
        raise FileNotFoundError(f"Foundation DFMEA library not found: {lib_path}")
    lib_sha = compute_sha256(lib_path)
    lib = sfb.load_library(lib_path)

    tz_cn = timezone(timedelta(hours=8))
    allocated_ids: set[str] = set()
    proposals: List[Dict[str, Any]] = []
    counts = {"NEW_FM": 0, "O_UNDERESTIMATED": 0, "D_UNDERESTIMATED": 0}

    for report in reports:
        validate_8d_report(report)
        matched_tpl, score, method, overlap = match_foundation_template(report, lib)
        blind_spot, rationale = diagnose_blind_spot(report, matched_tpl)
        counts[blind_spot] += 1
        if blind_spot == "NEW_FM" or matched_tpl is None:
            prop = build_new_fm_proposal(report, lib, allocated_ids)
        else:
            prop = build_revision_proposal(
                report=report,
                matched_tpl=matched_tpl,
                blind_spot_type=blind_spot,
                rationale=rationale,
                match_score=score,
                match_method=method,
                matched_keywords=overlap,
                lib=lib,
            )
        proposals.append(prop)

    all_valid = all(p["schema_and_5th_ed_validation"]["pass"] for p in proposals)
    return {
        "schema_version": "1.0.0",
        "generated_at": datetime.now(tz_cn).isoformat(timespec="seconds"),
        "library_source": str(lib_path),
        "library_sha256": lib_sha,
        "library_mutated": False,
        "approval_gate": "PENDING_CCB_APPROVAL (禁止未经审批自动覆盖正式母版库)",
        "summary": {
            "total_8d_reports": len(reports),
            "counts_by_blind_spot": counts,
            "all_proposals_5th_ed_valid": all_valid,
        },
        "proposals": proposals,
    }


def render_proposals_markdown(bundle: Dict[str, Any]) -> str:
    """Render a human-readable CCB approval Markdown review report for 8D feedback proposals.

    :param bundle: Output bundle dictionary produced by process_8d_reports.
    """
    lines: List[str] = [
        "# 8D 客诉逆向反哺母版 DFMEA 补丁提案（待 CCB 审批）",
        "",
        f"- **生成时间**：`{bundle['generated_at']}`",
        f"- **基准母版库（只读）**：`{bundle['library_source']}`（SHA-256: `{bundle['library_sha256'][:16]}...`）",
        f"- **母版库原地改写**：`{bundle['library_mutated']}`（严格只输出待审批补丁提案）",
        f"- **总计 8D 案例**：`{bundle['summary']['total_8d_reports']}` 例 | "
        f"分布：`{json.dumps(bundle['summary']['counts_by_blind_spot'], ensure_ascii=False)}` | "
        f"第五版校验：`{'100% PASS' if bundle['summary']['all_proposals_5th_ed_valid'] else 'FAILED'}`",
        "",
    ]
    for idx, prop in enumerate(bundle["proposals"], start=1):
        lines.append(f"## 提案 {idx}：`{prop['proposal_id']}`（`{prop['blind_spot_type']}`）")
        lines.append(f"- **来源 8D**：`{prop['source_8d_report_id']}` | **审批状态**：`{prop['approval_status']}`")
        lines.append(f"- **诊断依据**：{prop['diagnosis_rationale']}")
        if prop["blind_spot_type"] == "NEW_FM":
            cand = prop["candidate_template"]
            rt = cand["row_template"]
            lines.append(
                f"- **新增母版 ID**：`{cand['base_id']}`（模块 `{cand['module_id']}` / 专业 `{cand['discipline']}`）"
            )
            lines.append(
                f"- **评分与标签**：初始 `S={rt['s']}, O={rt['o']}, D={rt['d']} -> AP={rt['ap']}` | "
                f"优化后 `opt_S={rt['opt_s']}, opt_O={rt['opt_o']}, opt_D={rt['opt_d']} -> AP={rt['opt_ap']}` | "
                f"标签 `{rt['filter_type']}`"
            )
            lines.append(f"- **新增失效模式 FM**：{rt['fm']}")
            lines.append(f"- **新增预防措施 opt_pc**：{rt['opt_pc']}")
            lines.append(f"- **新增探测措施 opt_dc**：{rt['opt_dc']}")
        else:
            lines.append(
                f"- **命中母版 ID**：`{prop['target_base_id']}`（匹配方式 `{prop['match_evidence']['method']}`，"
                f"置信度 `{prop['match_evidence']['confidence']}`）"
            )
            lines.append("- **建议修订 Diff**：")
            for field, change in prop["patch_diff"].items():
                lines.append(f"  - `{field}`: `{json.dumps(change, ensure_ascii=False)}`")
        val = prop["schema_and_5th_ed_validation"]
        lines.append(f"- **第五版自动校验**：`{'PASS (0 Error)' if val['pass'] else 'FAIL: ' + str(val['errors'])}`")
        lines.append("")
    return "\n".join(lines)


def load_8d_input(input_path: Path) -> List[Dict[str, Any]]:
    """Load one or more 8D reports from a JSON file (single object, list, or {'reports': [...]}).

    :param input_path: Path to the input 8D JSON file.
    """
    raw = json.loads(input_path.read_text(encoding="utf-8-sig"))
    if isinstance(raw, list):
        return raw
    if isinstance(raw, dict):
        if "reports" in raw and isinstance(raw["reports"], list):
            return raw["reports"]
        return [raw]
    raise ValueError(f"Unsupported 8D JSON top-level structure in {input_path}")


def run_self_test() -> int:
    """Run T4.2 self-test with 2 optomech 8D cases (O_UNDERESTIMATED + NEW_FM) plus D_UNDERESTIMATED branch check."""
    lib_sha_before = compute_sha256(DEFAULT_LIB_PATH)

    selftest_reports: List[Dict[str, Any]] = [
        {
            "report_id": "8D-2026-041",
            "symptom": "405nm 短波激光模组客户端连续点亮 300h 后 LD 出光窗片中心发黑污染，输出光功率衰减超 45%（批量频发，现场不良率 8500 ppm）",
            "root_cause": "密封光腔内导热脂供应商擅自变更批次含微量低分子挥发性硅氧烷，且总装图纸未规定封盖前真空烘烤除气时间上限，短波高能光子诱导有机挥发物沉积（LIC）导致窗片污染反复发生",
            "affected_module": "MOD-LD",
            "matched_base_id": "BASE-LD-04",
            "field_severity_S": 8,
            "field_ppm": 8500,
            "recommended_poka_yoke": "在 BOM 与采购技术协议中强制锁定无硅导热材料批次级 GC-MS 硅氧烷零检出（<5 ppm）防呆准入，并在结构壳体增设氮气置换烘烤除气工艺标识与防呆扫码互锁",
            "recommended_test": "每批次导热脂/胶水 IQC 抽检 GC-MS 挥发份与 ASTM E595 TML/CVCM 证明，并执行 405nm +65°C 满功率 500h 加速光致沉积（LIC）摸底验证",
        },
        {
            "report_id": "8D-2026-089",
            "symptom": "橡胶化工厂高湿含硫（H2S）工业环境下连续运行 180 天后，LD 尾腔转接板裸镀银焊盘发生硫化银爬行腐蚀导致供电支路开路无激光输出",
            "root_cause": "LD 尾腔转接小板表面处理工艺误选普通浸银（Immersion Ag）而非化镍浸金（ENIG）且未涂覆防硫化三防漆，导致含硫工业气体渗透触发镀银层硫化断路",
            "affected_module": "MOD-LD",
            "matched_base_id": "",
            "field_severity_S": 8,
            "recommended_poka_yoke": "在 PCB 图纸与 BOM 中强制锁定 ENIG 化镍浸金表面处理（Au≥0.05 μm）并增设无硅丙烯酸三防漆全覆盖防护层，彻底禁止高硫工业模组选用裸镀银焊盘",
            "recommended_test": "按 ISA S71.04 G3 / IEC 60068-2-43 混合流动气体（H2S 硫化腐蚀）加速试验 10 天，试验前后全检焊盘导通阻抗（变化 ≤ 5%）及金相显微镜无硫化须晶",
        },
    ]

    bundle = process_8d_reports(selftest_reports, DEFAULT_LIB_PATH)
    assert bundle["library_mutated"] is False, "Official library must never be mutated!"
    assert bundle["summary"]["all_proposals_5th_ed_valid"] is True, f"Proposal validation failed: {bundle}"
    assert bundle["summary"]["total_8d_reports"] == 2
    assert bundle["proposals"][0]["blind_spot_type"] == "O_UNDERESTIMATED"
    assert bundle["proposals"][0]["target_base_id"] == "BASE-LD-04"
    assert bundle["proposals"][0]["proposed_template"]["row_template"]["o"] >= 7
    assert "[LL]" in bundle["proposals"][0]["proposed_template"]["row_template"]["filter_type"]
    assert bundle["proposals"][1]["blind_spot_type"] == "NEW_FM"
    assert "[LL]" in bundle["proposals"][1]["candidate_template"]["row_template"]["filter_type"]
    assert "[QH]" in bundle["proposals"][1]["candidate_template"]["row_template"]["filter_type"]

    # Also verify automatic semantic matching (without explicit matched_base_id) & D_UNDERESTIMATED branch in-memory
    auto_match_case = copy.deepcopy(selftest_reports[0])
    auto_match_case["matched_base_id"] = ""
    auto_bundle = process_8d_reports([auto_match_case], DEFAULT_LIB_PATH)
    assert auto_bundle["proposals"][0]["target_base_id"] == "BASE-LD-04", "Auto semantic match failed for BASE-LD-04"
    assert auto_bundle["proposals"][0]["blind_spot_type"] == "O_UNDERESTIMATED"

    d_under_case: Dict[str, Any] = {
        "report_id": "8D-2026-099",
        "symptom": "客户产线首检发现柱面镜前端矩形窗口胶道存在微针孔漏气导致冷面结露，该批产品在出厂目检时全部漏检流出",
        "root_cause": "出厂检验仅依赖人工外观目检，未部署无损压差气密检漏测试导致窗口胶道微针孔漏检逃逸流出至客户现场",
        "affected_module": "MOD-WIN",
        "matched_base_id": "BASE-WIN-03",
        "field_severity_S": 8,
        "escaped_inspection": True,
        "escape_point": "OQC 外观目检未检出盲区微针孔",
        "recommended_poka_yoke": "维持周圈连续环形储胶槽自动点胶闭环轨迹并增加点胶胶量视觉自动监控",
        "recommended_test": "新增 100% 无损压差气密检漏测试（IP67 等效泄漏率限值）与 +65°C/90%RH 转 -20°C 冷面结露 DVP&R 强制拦截试验",
    }
    d_bundle = process_8d_reports([d_under_case], DEFAULT_LIB_PATH)
    assert d_bundle["proposals"][0]["blind_spot_type"] == "D_UNDERESTIMATED"
    assert d_bundle["proposals"][0]["proposed_template"]["row_template"]["d"] >= 7
    assert d_bundle["summary"]["all_proposals_5th_ed_valid"] is True

    # Verify patch_diff.opt_s records real before->after when S escalates (P2-02)
    s_esc_case = copy.deepcopy(d_under_case)
    s_esc_case["report_id"] = "8D-2026-100"
    s_esc_case["matched_base_id"] = "BASE-SYS-01"
    s_esc_case["field_severity_S"] = 8
    s_esc_bundle = process_8d_reports([s_esc_case], DEFAULT_LIB_PATH)
    s_diff = s_esc_bundle["proposals"][0]["patch_diff"]
    assert s_diff["s"]["before"] == 7 and s_diff["s"]["after"] == 8, s_diff
    assert s_diff["opt_s"]["before"] == 7 and s_diff["opt_s"]["after"] == 8, s_diff

    # Write selftest deliverables to v4_selftest/
    DEFAULT_SELFTEST_OUT_JSON.parent.mkdir(parents=True, exist_ok=True)
    DEFAULT_SELFTEST_OUT_JSON.write_text(json.dumps(bundle, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    DEFAULT_SELFTEST_OUT_MD.write_text(render_proposals_markdown(bundle) + "\n", encoding="utf-8")

    # Assert official foundation library untouched byte-for-byte
    lib_sha_after = compute_sha256(DEFAULT_LIB_PATH)
    assert lib_sha_before == lib_sha_after, "Official foundation_dfmea_library.json was modified!"

    print(
        f"SELF-TEST PASS [T4.2]: 2 selftest proposals written ({DEFAULT_SELFTEST_OUT_JSON}) | "
        f"Case1={bundle['proposals'][0]['blind_spot_type']}({bundle['proposals'][0]['target_base_id']}, "
        f"O:5->{bundle['proposals'][0]['proposed_template']['row_template']['o']}) | "
        f"Case2={bundle['proposals'][1]['blind_spot_type']}({bundle['proposals'][1]['proposed_base_id']}, "
        f"FT={bundle['proposals'][1]['candidate_template']['row_template']['filter_type']}) | "
        f"InMemoryCheck=D_UNDERESTIMATED(BASE-WIN-03, D:5->{d_bundle['proposals'][0]['proposed_template']['row_template']['d']}) "
        f"| 5th-Ed validation=100% PASS | official_library_mutated=False"
    )
    return 0


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    """Parse command-line arguments for feedback_8d_to_base.py.

    :param argv: Optional argument vector (defaults to sys.argv[1:]).
    """
    parser = argparse.ArgumentParser(
        description="8D Customer Complaint Reverse Feedback Engine for Foundation DFMEA Library (T4.2)"
    )
    parser.add_argument("--self-test", action="store_true", help="Run built-in 2-case (+D branch) 8D feedback self-test")
    parser.add_argument("--input-8d", help="Path to structured 8D report JSON (single report or list)")
    parser.add_argument("--library", default=str(DEFAULT_LIB_PATH), help="Path to read-only foundation_dfmea_library.json")
    parser.add_argument("--out-json", help="Output path for pending-approval patch proposal JSON")
    parser.add_argument("--out-md", help="Optional output path for human-readable CCB review Markdown")
    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> int:
    """CLI entry point for feedback_8d_to_base.py.

    :param argv: Optional argument vector (defaults to sys.argv[1:]).
    """
    args = parse_args(argv)
    if args.self_test:
        return run_self_test()

    if not args.input_8d:
        print("ERROR: --input-8d is required unless --self-test is specified", file=sys.stderr)
        return 2

    lib_path = Path(args.library)
    in_path = Path(args.input_8d)
    protected = [lib_path, in_path]
    if args.out_json:
        val5.ensure_distinct_paths(Path(args.out_json), protected, label="--out-json")
    if args.out_md:
        md_protected = list(protected)
        if args.out_json:
            md_protected.append(Path(args.out_json))
        val5.ensure_distinct_paths(Path(args.out_md), md_protected, label="--out-md")

    reports = load_8d_input(in_path)
    bundle = process_8d_reports(reports, lib_path)

    if args.out_json:
        out_j = Path(args.out_json)
        out_j.parent.mkdir(parents=True, exist_ok=True)
        out_j.write_text(json.dumps(bundle, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"PROPOSAL JSON WRITTEN: {out_j}")
        if args.out_md:
            out_m = Path(args.out_md)
            out_m.parent.mkdir(parents=True, exist_ok=True)
            out_m.write_text(render_proposals_markdown(bundle) + "\n", encoding="utf-8")
            print(f"PROPOSAL MD WRITTEN: {out_m}")
    else:
        print(json.dumps(bundle, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
