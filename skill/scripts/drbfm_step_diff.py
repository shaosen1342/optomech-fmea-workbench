#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Toyota DRBFM (Design Review Based on Failure Mode) STEP Geometry Change-Point Differ.

Compares two step-document-reader report.json snapshots (e.g. v2 vs v3, or v3 vs v4 ECN)
and produces a Change-Point x Interface Ripple Matrix following Toyota GD3 discipline.
"""

from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path
from typing import Any, Dict, List


def _index_instances(report: Dict[str, Any]) -> Dict[str, Dict[str, Any]]:
    """Index model instances by normalized MeshName.

    :param report: Parsed report.json dictionary from step-document-reader.
    """
    out: Dict[str, Dict[str, Any]] = {}
    for inst in report.get("model", {}).get("instances", []):
        name = str(inst.get("MeshName") or inst.get("node") or "unknown")
        out[name] = inst
    return out


def diff_step_reports(old_rep: Dict[str, Any], new_rep: Dict[str, Any]) -> Dict[str, Any]:
    """Compute part-level geometry change points and DRBFM GD3 prompts between two STEP reports.

    :param old_rep: Baseline version report.json dictionary.
    :param new_rep: Revised version report.json dictionary.
    """
    old_map = _index_instances(old_rep)
    new_map = _index_instances(new_rep)
    all_parts = sorted(set(old_map) | set(new_map))

    change_points: List[Dict[str, Any]] = []
    cp_idx = 1

    for pname in all_parts:
        if pname not in old_map:
            change_points.append({
                "cp_id": f"DRBFM-CP-{cp_idx:02d}",
                "part": pname,
                "change_type": "ADDED_PART",
                "geometry_deltas": [f"新增零件，外形 {new_map[pname].get('extentMm')} mm"],
                "gd3_review_questions": [
                    "新增零件与相邻基准件的公差链及 ΔCTE 配合间隙是否校核？",
                    "新增零件是否引入新的装配顺序约束、UV 遮光盲区或挥发污染源？",
                    "DVP&R 是否已补充针对该新增零件的极限环境与振动摸底项？",
                ],
            })
            cp_idx += 1
            continue

        if pname not in new_map:
            change_points.append({
                "cp_id": f"DRBFM-CP-{cp_idx:02d}",
                "part": pname,
                "change_type": "REMOVED_PART",
                "geometry_deltas": [f"移除既有零件（原体积 {round(old_map[pname].get('volumeMm3', 0.0), 2)} mm³）"],
                "gd3_review_questions": [
                    "被移除零件原本承担的隐性防呆、遮光、散热或应力缓冲功能由谁承接？",
                    "移除后相邻配合件的自由度约束或密封路径是否退化？",
                ],
            })
            cp_idx += 1
            continue

        o, n = old_map[pname], new_map[pname]
        deltas: List[str] = []

        o_ext = [round(float(x), 3) for x in o.get("extentMm", [0, 0, 0])]
        n_ext = [round(float(x), 3) for x in n.get("extentMm", [0, 0, 0])]
        if any(abs(a - b) >= 0.01 for a, b in zip(o_ext, n_ext)):
            deltas.append(f"外形包络变更: {o_ext} -> {n_ext} mm")

        o_vol = float(o.get("volumeMm3", 0.0))
        n_vol = float(n.get("volumeMm3", 0.0))
        if abs(n_vol - o_vol) >= 0.5:
            pct = 100.0 * (n_vol - o_vol) / max(o_vol, 1e-6)
            deltas.append(f"体积变更: {o_vol:.2f} -> {n_vol:.2f} mm³ ({pct:+.2f}%)")

        o_faces = int(o.get("brep", {}).get("faceCount", 0))
        n_faces = int(n.get("brep", {}).get("faceCount", 0))
        if o_faces != n_faces:
            deltas.append(f"B-Rep 面数变更: {o_faces} -> {n_faces} ({n_faces - o_faces:+d} 面)")

        o_cyls = set(round(float(d), 3) for d in o.get("brep", {}).get("cylindricalDiametersMm", []))
        n_cyls = set(round(float(d), 3) for d in n.get("brep", {}).get("cylindricalDiametersMm", []))
        added_cyl = sorted(n_cyls - o_cyls)
        removed_cyl = sorted(o_cyls - n_cyls)
        if added_cyl or removed_cyl:
            deltas.append(f"圆柱特征直径变更: 移除 {removed_cyl} mm / 新增 {added_cyl} mm")

        if deltas:
            change_points.append({
                "cp_id": f"DRBFM-CP-{cp_idx:02d}",
                "part": pname,
                "change_type": "MODIFIED_GEOMETRY",
                "geometry_deltas": deltas,
                "gd3_review_questions": [
                    f"【GD3-1 老设计优点保护】{pname} 改动前依赖原几何保证的定位基准、刚度、导热或防呆边界是否受损？",
                    f"【GD3-2 界面波及检查】上述特征变更（{'; '.join(deltas[:2])}）是否改变与相邻光学件/结构件的配合间隙、胶厚、低温 -40°C S1 应力或光锥通光包络？",
                    f"【GD3-3 针对性验证】DFMEA 对应条目与 DVP&R 是否已针对此变化点更新公差链与极限摸底试验？",
                ],
            })
            cp_idx += 1

    return {
        "old_source": old_rep.get("source", {}).get("name", "baseline"),
        "new_source": new_rep.get("source", {}).get("name", "revised"),
        "total_parts_checked": len(all_parts),
        "change_point_count": len(change_points),
        "change_points": change_points,
    }


def run_self_test(sample_report_path: Path) -> int:
    """Simulate a realistic DEMO-LLP-V1 -> v4 ECN revision and verify DRBFM change-point detection.

    :param sample_report_path: Path to an existing step-document-reader report.json.
    """
    base_rep = json.loads(sample_report_path.read_text(encoding="utf-8"))
    rev_rep = copy.deepcopy(base_rep)
    rev_rep["source"]["name"] = "DEMO-LLP-V2_ECN_Simulated.STEP"

    for inst in rev_rep["model"]["instances"]:
        nm = inst["MeshName"]
        if "LD压环" in nm:
            # STR-09 ECN: expand bore 3.5 -> 4.7 mm
            cyls = [4.7 if abs(d - 3.5) < 0.01 else d for d in inst["brep"]["cylindricalDiametersMm"]]
            inst["brep"]["cylindricalDiametersMm"] = cyls
            inst["volumeMm3"] -= 11.2
        elif "透镜整形托" in nm or "透镜鲍威尔托" in nm:
            # STR-03/04/06 & PRC-01 ECN: expand bore 6.0 -> 6.06 mm + add relief & 3x dispensing holes
            cyls = [6.06 if abs(d - 6.0) < 0.01 else d for d in inst["brep"]["cylindricalDiametersMm"]]
            inst["brep"]["cylindricalDiametersMm"] = cyls
            inst["brep"]["faceCount"] += 10
            inst["volumeMm3"] -= 9.5
        elif "散热筒" in nm:
            # STR-02 ECN: add TO-56 anti-rotation boss + dimple
            inst["brep"]["faceCount"] += 4
            inst["volumeMm3"] += 1.2

    res = diff_step_reports(base_rep, rev_rep)
    assert res["change_point_count"] == 3, res
    print(json.dumps({"self_test": "PASS", "drbfm_diff": res}, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Toyota DRBFM Dual-Version STEP Geometry Diff Engine")
    parser.add_argument("--old-report", help="Baseline STEP parse report.json")
    parser.add_argument("--new-report", help="Revised STEP parse report.json")
    parser.add_argument("--self-test", help="Path to a single report.json to simulate a v3->v4 ECN self-test")
    parser.add_argument("--out", help="Optional output JSON path")
    args = parser.parse_args()

    if args.self_test:
        return run_self_test(Path(args.self_test))
    if not (args.old_report and args.new_report):
        parser.error("Provide --old-report and --new-report, or --self-test <report.json>")

    old_rep = json.loads(Path(args.old_report).read_text(encoding="utf-8"))
    new_rep = json.loads(Path(args.new_report).read_text(encoding="utf-8"))
    res = diff_step_reports(old_rep, new_rep)
    if args.out:
        out_p = Path(args.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(res, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"DRBFM DIFF WRITTEN: {out_p} ({res['change_point_count']} change points)")
    else:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
