#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Tailor and instantiate project DFMEA JSON slices from Opto-Mechanical Foundation DFMEA Library.

Usage examples:
1. List available modules & noise coverage:
   python scaffold_from_base.py --list-modules
2. Run synthetic cross-project reuse self-test (e.g. TO-38 450nm Rod-Lens Module):
   python scaffold_from_base.py --verify-library
3. Instantiate tailored DFMEA JSON for a new project:
   python scaffold_from_base.py --modules MOD-SYS,MOD-LD,MOD-BARREL,MOD-HSG --set project_code=DEMO-638-V1 --set owner_optics=张三 --set owner_structure=李四 --set owner_process=王五 --out outputs/new_dfmea.json
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

SKILL_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_LIB_PATH = SKILL_ROOT / "resources" / "foundation_dfmea_library.json"
sys.path.insert(0, str(Path(__file__).resolve().parent))
import validate_dfmea_5th as val5  # noqa: E402


SLOT_RE = re.compile(r"\{\{([a-zA-Z0-9_]+)\}\}")


def load_library(lib_path: Path = DEFAULT_LIB_PATH) -> Dict[str, Any]:
    """Load the Foundation DFMEA JSON library.

    :param lib_path: Path to foundation_dfmea_library.json.
    """
    return json.loads(lib_path.read_text(encoding="utf-8"))


def render_slots(text: Any, params: Dict[str, str]) -> Any:
    """Render {{param}} slots inside strings while leaving ints/blanks untouched.

    :param text: Template value (string, int, or empty).
    :param params: Parameter key-value mapping.
    """
    if not isinstance(text, str) or "{{" not in text:
        return text

    def _sub(match: re.Match[str]) -> str:
        key = match.group(1)
        if key not in params:
            raise KeyError(f"Missing required template parameter: {{{{{key}}}}}")
        return str(params[key])

    return SLOT_RE.sub(_sub, text)


def instantiate_dfmea(
    lib: Dict[str, Any],
    selected_modules: Optional[List[str]] = None,
    overrides: Optional[Dict[str, str]] = None,
    exclude_base_ids: Optional[set[str]] = None,
) -> Dict[str, Any]:
    """Tailor and instantiate DFMEA rows and analytical templates for a target project.

    :param lib: Loaded foundation library dictionary.
    :param selected_modules: Optional list of module IDs to include (defaults to all 5).
    :param overrides: Optional project parameter overrides merged onto default_parameters.
    :param exclude_base_ids: Optional set of base_id entries to prune during tailoring.
    """
    params = dict(lib["default_parameters"])
    if overrides:
        params.update({k: str(v) for k, v in overrides.items()})

    valid_mods = {m["module_id"] for m in lib["modules"]}
    mods = selected_modules or [m["module_id"] for m in lib["modules"]]
    unknown = set(mods) - valid_mods
    if unknown:
        raise ValueError(f"Unknown module IDs: {sorted(unknown)} (available: {sorted(valid_mods)})")

    excl = exclude_base_ids or set()
    rows: List[Dict[str, Any]] = []
    pfmea_cascade_table: List[Dict[str, Any]] = []
    dvpr_plan_table: List[Dict[str, Any]] = []
    noise_coverage: Dict[str, int] = {f"N{i}": 0 for i in range(1, 6)}

    seq = 1
    for tpl in lib["templates"]:
        if tpl["module_id"] not in mods or tpl["base_id"] in excl:
            continue
        rid = f"FM-{seq:02d}"
        seq += 1
        rendered_row: Dict[str, Any] = {"row_id": rid, "source_base_id": tpl["base_id"], "module_id": tpl["module_id"]}
        for k, v in tpl["row_template"].items():
            rendered_row[k] = render_slots(v, params)
        rows.append(rendered_row)

        for nf in tpl.get("noise_factors", []):
            if nf in noise_coverage:
                noise_coverage[nf] += 1

        if rendered_row["ap"] in ("H", "M") or "[S]" in str(rendered_row["filter_type"]):
            pfmea_cascade_table.append({
                "dfmea_row_id": rid,
                "source_base_id": tpl["base_id"],
                "special_char": rendered_row["filter_type"],
                "inherited_severity_S": tpl["severity_inherited_to_pfmea"],
                "product_characteristic": rendered_row["child_element"],
                "pfmea_process_control_focus": render_slots(tpl["pfmea_process_cascade"], params),
            })
            dvpr_plan_table.append({
                "dfmea_row_id": rid,
                "dvpr_test_code": tpl["dvpr_test_anchor"],
                "verification_method": rendered_row["opt_dc"],
                "owner": rendered_row["owner_name"],
                "target_evidence": rendered_row["evidence"],
            })

    notes = [
        {
            "calc_id": c["calc_id"],
            "discipline": c["discipline"],
            "text": render_slots(c["template_text"], params),
        }
        for c in lib.get("analytical_calculation_templates", [])
    ]

    return {
        "project_code": params["project_code"],
        "system_name": params["system_name"],
        "selected_modules": mods,
        "reuse_row_count": len(rows),
        "noise_factor_coverage": noise_coverage,
        "rows": rows,
        "analytical_notes": notes,
        "pfmea_severity_cascade_preview": pfmea_cascade_table,
        "dvpr_verification_preview": dvpr_plan_table,
    }


def list_modules_cli(lib: Dict[str, Any]) -> int:
    """Print human-readable summary of Foundation DFMEA modules and templates.

    :param lib: Loaded foundation library dictionary.
    """
    print(f"=== {lib['library_name']} (v{lib['schema_version']}) ===")
    for m in lib["modules"]:
        mid = m["module_id"]
        m_tpls = [t for t in lib["templates"] if t["module_id"] == mid]
        noises = sorted({n for t in m_tpls for n in t["noise_factors"]})
        print(f"\n[{mid}] {m['module_name']} ({len(m_tpls)} 条母版链 | 覆盖噪声: {','.join(noises)})")
        print(f"  适用产品: {', '.join(m['applicable_products'])}")
        for t in m_tpls:
            rt = t["row_template"]
            print(f"  - {t['base_id']} ({t['discipline']}, S={rt['s']}, 初始AP={rt['ap']}, {rt['filter_type']}): CAD触发=[{t['cad_trigger_rule']}]")
    return 0


def verify_library_cli(lib: Dict[str, Any]) -> int:
    """Run two cross-project tailoring simulations and audit via validate_dfmea_5th.py.

    :param lib: Loaded foundation library dictionary.
    """
    # Simulation A: Full 5-module 450nm TO-38 Line-Laser Sensor (28 rows = 100% module coverage)
    sim_full = instantiate_dfmea(
        lib,
        selected_modules=["MOD-SYS", "MOD-LD", "MOD-BARREL", "MOD-WIN", "MOD-HSG"],
        overrides={
            "project_code": "DEMO-450-TO38-V1",
            "system_name": "GO-450-TO38 蓝光三维线激光传感器总成",
            "end_product_type": "焊缝跟踪三维视觉传感器",
            "ld_package_type": "TO-38",
            "ld_base_dia_mm": "3.80",
            "shaper_part_name": "棒镜-v1",
            "shaper_type_name": "棒镜",
            "shaper_short_name": "棒镜",
            "bfl_mm": "1.45",
            "align_gap_mm": "0.180",
            "align_gap_um": "180.0",
            "window_dims_mm": "28.00 × 5.00 × 4.00",
            "window_aperture_mm": "28.00 × 5.00",
            "barrel_fit_dia_mm": "9.00",
            "owner_optics": "赵光学",
            "owner_structure": "钱结构",
            "owner_process": "孙工艺",
        },
    )
    # Simulation B: Tailored 4-module Collimated Structured-Light Projector without elongated cylindrical window (24/28 = 85.7% >= 70% reuse)
    sim_tailored = instantiate_dfmea(
        lib,
        selected_modules=["MOD-SYS", "MOD-LD", "MOD-BARREL", "MOD-HSG"],
        overrides={
            "project_code": "DEMO-DOE-638-V1",
            "system_name": "GO-DOE-638 结构光投射模组",
            "shaper_part_name": "DOE衍射光学元件",
            "shaper_type_name": "DOE元件",
            "shaper_short_name": "DOE",
            "owner_optics": "赵光学",
            "owner_structure": "钱结构",
            "owner_process": "孙工艺",
        },
    )

    allowed = {"赵光学", "钱结构", "孙工艺"}
    for tag, payload in [("Full-5Mod-TO38", sim_full), ("Tailored-4Mod-DOE", sim_tailored)]:
        errs: List[str] = []
        warns: List[str] = []
        for r in payload["rows"]:
            e, w = val5.audit_row_dict(r, allowed_owners=allowed)
            errs.extend(e)
            warns.extend(w)
            # Ensure zero unrendered {{...}} slots remain
            raw_dump = json.dumps(r, ensure_ascii=False)
            if "{{" in raw_dump or "}}" in raw_dump:
                errs.append(f"[{r['row_id']}] unrendered template slot remained in row!")
        sc = val5.compute_scorecard(payload["rows"], errs, warns, has_4_sheets=True)
        missing_noises = [k for k, cnt in payload["noise_factor_coverage"].items() if cnt == 0]
        if missing_noises:
            errs.append(f"{tag}: P-Diagram noise factors uncovered: {missing_noises}")
        if errs or not sc["pass_gate_90"]:
            print(f"VERIFY FAILED on {tag}: errs={errs}, scorecard={sc}")
            return 1
        print(
            f"VERIFY PASS [{tag}]: rows={payload['reuse_row_count']} | score={sc['total_score']}/100 "
            f"| noises={payload['noise_factor_coverage']} | PFMEA_cascade={len(payload['pfmea_severity_cascade_preview'])} "
            f"| DVP&R_items={len(payload['dvpr_verification_preview'])}"
        )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Foundation / Base DFMEA Tailoring & Scaffolding Engine")
    parser.add_argument("--library", default=str(DEFAULT_LIB_PATH), help="Path to foundation_dfmea_library.json")
    parser.add_argument("--list-modules", action="store_true", help="List reusable optomech DFMEA modules")
    parser.add_argument("--verify-library", action="store_true", help="Run cross-project instantiation & audit self-test")
    parser.add_argument("--modules", help="Comma-separated module IDs (e.g. MOD-SYS,MOD-LD,MOD-BARREL,MOD-WIN,MOD-HSG)")
    parser.add_argument("--exclude", help="Comma-separated base_id items to exclude during tailoring")
    parser.add_argument("--params-json", help="Optional JSON file with project parameter overrides")
    parser.add_argument("--set", action="append", default=[], help="Key=Value parameter override (repeatable)")
    parser.add_argument("--out", help="Output path for instantiated DFMEA JSON")
    parser.add_argument("--preview", action="store_true", help="Print truncated human preview instead of full JSON stdout")
    args = parser.parse_args()

    lib_path = Path(args.library)
    if args.out:
        protected = [lib_path]
        if args.params_json:
            protected.append(Path(args.params_json))
        val5.ensure_distinct_paths(Path(args.out), protected, label="--out")

    lib = load_library(lib_path)
    if args.list_modules:
        return list_modules_cli(lib)
    if args.verify_library:
        return verify_library_cli(lib)

    overrides: Dict[str, str] = {}
    if args.params_json:
        overrides.update(json.loads(Path(args.params_json).read_text(encoding="utf-8")))
    for kv in args.set:
        if "=" not in kv:
            raise ValueError(f"--set expects KEY=VALUE, got {kv!r}")
        k, v = kv.split("=", 1)
        overrides[k.strip()] = v.strip()

    mods = [m.strip() for m in args.modules.split(",") if m.strip()] if args.modules else None
    excl = {x.strip() for x in args.exclude.split(",") if x.strip()} if args.exclude else None
    result = instantiate_dfmea(lib, selected_modules=mods, overrides=overrides, exclude_base_ids=excl)

    if args.out:
        out_p = Path(args.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"SCAFFOLD WRITTEN: {out_p} ({result['reuse_row_count']} rows across {result['selected_modules']})")
    elif args.preview:
        print(json.dumps(result, ensure_ascii=False, indent=2)[:4000])
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
