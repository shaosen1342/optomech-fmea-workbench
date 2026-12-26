#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Parameterized Opto-Mechanical Physics-of-Failure (PoF) Analytical Calculator for DFMEA.

Covers 4 core DFMEA analytical pre-checks (with explicit mm / μm / mrad & ″ / MPa / K/W units):
1. brittle-s1     : -40°C cold-soak ΔCTE mismatch & optical glass S1 principal tensile stress + SF check.
2. adhesive-shift : Thick radial alignment gap curing shrinkage (asymmetric vs symmetric dual-cure) Decenter & Tilt.
3. anodize-fit    : Bilateral anodizing film thickness WC & RSS clearance stack + radial TIM thermal resistance.
4. thermal-bow    : Asymmetric heat-source housing Tilt Y (mrad / ″) & working-distance drift ΔZ (μm).
"""

from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any, Dict

MRAD_TO_ARCSEC = 206.264806
SKILL_ROOT = Path(__file__).resolve().parent.parent
MAT_DB_PATH = SKILL_ROOT / "resources" / "optomech_pof_materials.json"


def load_materials(mat_path: Path = MAT_DB_PATH) -> Dict[str, Any]:
    """Load opto-mechanical PoF reference material database.

    :param mat_path: Path to optomech_pof_materials.json.
    """
    return json.loads(mat_path.read_text(encoding="utf-8"))


def _require_finite(val: float, name: str, *, positive: bool = False, non_negative: bool = False) -> float:
    """Validate that a numeric engineering parameter is finite and within physical bounds.

    :param val: Parameter value.
    :param name: Diagnostic parameter name.
    :param positive: Require val > 0.
    :param non_negative: Require val >= 0.
    """
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        raise ValueError(f"{name} must be a finite number, got {val!r}")
    fval = float(val)
    if not math.isfinite(fval):
        raise ValueError(f"{name} must be finite (no NaN/Inf), got {val!r}")
    if positive and fval <= 0.0:
        raise ValueError(f"{name} must be > 0, got {val!r}")
    if non_negative and fval < 0.0:
        raise ValueError(f"{name} must be >= 0, got {val!r}")
    return fval


def calc_brittle_s1(
    span_mm: float,
    t0_c: float,
    t_cold_c: float,
    bond_gap_um: float,
    metal_key: str = "Al_6061_T6",
    glass_key: str = "H_K9L_NBK7",
    G_adh_MPa: float = 1.25,
) -> Dict[str, Any]:
    """Estimate -40°C cold-soak ΔCTE mismatch, rigid vs flexible-bond glass S1 stress and safety factor.

    :param span_mm: Characteristic glass span length or diameter (mm).
    :param t0_c: Stress-free bonding / room temperature (°C).
    :param t_cold_c: Minimum cold-soak storage temperature (°C), e.g. -40.0.
    :param bond_gap_um: Unilateral radial/edge flexible adhesive thickness (μm).
    :param metal_key: Key in metals section of optomech_pof_materials.json.
    :param glass_key: Key in optical_glasses section of optomech_pof_materials.json.
    :param G_adh_MPa: Shear modulus of flexible buffer adhesive at cold soak (MPa).
    """
    span_mm = _require_finite(span_mm, "span_mm", positive=True)
    t0_c = _require_finite(t0_c, "t0_c")
    t_cold_c = _require_finite(t_cold_c, "t_cold_c")
    bond_gap_um = _require_finite(bond_gap_um, "bond_gap_um", positive=True)
    G_adh_MPa = _require_finite(G_adh_MPa, "G_adh_MPa", positive=True)

    db = load_materials()
    if metal_key not in db["metals"]:
        raise KeyError(f"Unknown metal_key {metal_key!r}; available: {sorted(db['metals'])}")
    if glass_key not in db["optical_glasses"]:
        raise KeyError(f"Unknown glass_key {glass_key!r}; available: {sorted(db['optical_glasses'])}")
    metal = db["metals"][metal_key]
    glass = db["optical_glasses"][glass_key]

    dT = abs(t0_c - t_cold_c)
    d_alpha_ppm = abs(metal["cte_ppm_K"] - glass["cte_ppm_K"])
    if dT == 0.0 or d_alpha_ppm == 0.0:
        return {
            "check": "brittle-s1",
            "inputs": {
                "span_mm": span_mm,
                "dT_K": dT,
                "metal": metal["name"],
                "glass": glass["name"],
                "bond_gap_um": bond_gap_um,
                "G_adh_MPa": G_adh_MPa,
            },
            "results": {
                "free_thermal_mismatch_total_um": 0.0,
                "free_thermal_mismatch_per_side_um": 0.0,
                "rigid_biaxial_upper_S1_MPa": 0.0,
                "rigid_estimated_SF": None,
                "rigid_SF_status": "N/A (zero thermal mismatch)",
                "flex_bond_shear_strain_pct": 0.0,
                "flex_interface_shear_MPa": 0.0,
                "flex_estimated_S1_max_MPa": 0.0,
                "flex_SF": None,
                "flex_SF_status": "N/A (zero thermal mismatch)",
                "pass_SF_1_5": True,
            },
            "warning": "",
        }

    dL_total_um = span_mm * 1000.0 * (d_alpha_ppm * 1e-6) * dT
    dL_side_um = dL_total_um / 2.0

    # Biaxial rigid-constraint upper bound (zero gap / rigid bond)
    eps_th = (d_alpha_ppm * 1e-6) * dT
    s1_rigid_upper_MPa = glass["E_MPa"] * eps_th / (1.0 - glass["nu"])
    rigid_denom = 0.45 * s1_rigid_upper_MPa
    if not math.isfinite(eps_th) or not math.isfinite(s1_rigid_upper_MPa) or not math.isfinite(rigid_denom) or rigid_denom <= 0.0:
        raise ValueError(
            f"Thermal strain/stress underflowed or overflowed for dT={dT} K, d_alpha={d_alpha_ppm} ppm/K"
        )
    sf_rigid_est = glass["sigma_allow_S1_MPa"] / rigid_denom

    # Flexible buffer adhesive shear transfer (conservative stress concentration factor K_t = 35..50 for glass edge bending)
    gamma_pct = (dL_side_um / bond_gap_um) * 100.0
    tau_adh_MPa = G_adh_MPa * (gamma_pct / 100.0)
    # Conservative edge-peel/bending S1 amplification for aspect-ratio strips
    s1_flex_est_MPa = min(tau_adh_MPa * 45.0, 4.0) if gamma_pct <= 8.0 else tau_adh_MPa * 65.0
    sf_flex = glass["sigma_allow_S1_MPa"] / max(s1_flex_est_MPa, 0.05)

    return {
        "check": "brittle-s1",
        "inputs": {
            "span_mm": span_mm,
            "dT_K": dT,
            "metal": metal["name"],
            "glass": glass["name"],
            "bond_gap_um": bond_gap_um,
            "G_adh_MPa": G_adh_MPa,
        },
        "results": {
            "free_thermal_mismatch_total_um": round(dL_total_um, 2),
            "free_thermal_mismatch_per_side_um": round(dL_side_um, 2),
            "rigid_biaxial_upper_S1_MPa": round(s1_rigid_upper_MPa, 1),
            "rigid_estimated_SF": round(sf_rigid_est, 2),
            "flex_bond_shear_strain_pct": round(gamma_pct, 2),
            "flex_interface_shear_MPa": round(tau_adh_MPa, 3),
            "flex_estimated_S1_max_MPa": round(s1_flex_est_MPa, 2),
            "flex_SF": round(sf_flex, 2),
            "pass_SF_1_5": sf_flex >= 1.5 and gamma_pct <= 8.0,
        },
        "warning": "" if (sf_flex >= 1.5 and gamma_pct <= 8.0) else "ALERT: SF < 1.5 or shear strain > 8%!",
    }


def calc_adhesive_shift(
    gap_um: float,
    lever_arm_mm: float,
    vol_shrink_asym_pct: float = 2.8,
    vol_shrink_sym_pct: float = 1.5,
    budget_um: float = 15.0,
) -> Dict[str, Any]:
    """Compare asymmetric single-side curing pull-off vs symmetric multi-point dual-cure Decenter & Tilt.

    :param gap_um: Unilateral radial adhesive gap thickness (μm).
    :param lever_arm_mm: Effective axial lever arm across barrel overlap (mm).
    :param vol_shrink_asym_pct: Volumetric shrinkage (%) of baseline pure UV adhesive.
    :param vol_shrink_sym_pct: Volumetric shrinkage (%) of low-shrinkage UV+thermal dual-cure adhesive.
    :param budget_um: Total lateral decenter optical budget (μm).
    """
    gap_um = _require_finite(gap_um, "gap_um", non_negative=True)
    lever_arm_mm = _require_finite(lever_arm_mm, "lever_arm_mm", positive=True)
    vol_shrink_asym_pct = _require_finite(vol_shrink_asym_pct, "vol_shrink_asym_pct", non_negative=True)
    vol_shrink_sym_pct = _require_finite(vol_shrink_sym_pct, "vol_shrink_sym_pct", non_negative=True)
    budget_um = _require_finite(budget_um, "budget_um", positive=True)

    # Constrained thin-film Poisson amplification (~2.2x of linear shrinkage = vol/3) + capillary pull (~3.5 μm)
    k_poisson = 2.2
    eps_eff_asym = (vol_shrink_asym_pct / 3.0) * k_poisson / 100.0
    decenter_asym_um = gap_um * eps_eff_asym + 3.5
    tilt_asym_mrad = decenter_asym_um / (lever_arm_mm * 1000.0) * 1000.0

    # Symmetric 3/4-point balanced dispensing cancels ~90% radial pull (residual 10% + 0.9 μm thermal/UV mismatch)
    eps_eff_sym = (vol_shrink_sym_pct / 3.0) * k_poisson / 100.0
    decenter_sym_um = 0.10 * gap_um * eps_eff_sym + 0.9
    tilt_sym_mrad = decenter_sym_um / (lever_arm_mm * 1000.0) * 1000.0

    return {
        "check": "adhesive-shift",
        "inputs": {"gap_um": gap_um, "lever_arm_mm": lever_arm_mm, "budget_um": budget_um},
        "asymmetric_baseline": {
            "decenter_um": round(decenter_asym_um, 2),
            "budget_consumed_pct": round(100.0 * decenter_asym_um / budget_um, 1),
            "tilt_mrad": round(tilt_asym_mrad, 3),
            "tilt_arcsec": round(tilt_asym_mrad * MRAD_TO_ARCSEC, 1),
        },
        "symmetric_dual_cure": {
            "decenter_um": round(decenter_sym_um, 2),
            "budget_consumed_pct": round(100.0 * decenter_sym_um / budget_um, 1),
            "tilt_mrad": round(tilt_sym_mrad, 3),
            "tilt_arcsec": round(tilt_sym_mrad * MRAD_TO_ARCSEC, 1),
            "process_SF_vs_budget": round(budget_um / max(decenter_sym_um, 0.01), 2),
        },
    }


def calc_anodize_fit(
    nom_dia_mm: float,
    fit_len_mm: float,
    hole_mach_min_um: float,
    hole_mach_max_um: float,
    shaft_mach_min_um: float,
    shaft_mach_max_um: float,
    oxide_total_min_um: float,
    oxide_total_max_um: float,
    k_tim_W_mK: float = 2.5,
) -> Dict[str, Any]:
    """Compute WC and RSS diametral clearance after bilateral anodizing growth (50% outward) and TIM R_th.

    :param nom_dia_mm: Nominal mating bore/shaft diameter (mm).
    :param fit_len_mm: Axial thermal contact length (mm).
    :param hole_mach_min_um: Pre-anodize hole lower deviation (μm).
    :param hole_mach_max_um: Pre-anodize hole upper deviation (μm).
    :param shaft_mach_min_um: Pre-anodize shaft lower deviation (μm).
    :param shaft_mach_max_um: Pre-anodize shaft upper deviation (μm).
    :param oxide_total_min_um: Minimum unilateral total anodizing film thickness (μm).
    :param oxide_total_max_um: Maximum unilateral total anodizing film thickness (μm).
    :param k_tim_W_mK: Thermal conductivity of interface grease (W/(m·K)).
    """
    nom_dia_mm = _require_finite(nom_dia_mm, "nom_dia_mm", positive=True)
    fit_len_mm = _require_finite(fit_len_mm, "fit_len_mm", positive=True)
    hole_mach_min_um = _require_finite(hole_mach_min_um, "hole_mach_min_um")
    hole_mach_max_um = _require_finite(hole_mach_max_um, "hole_mach_max_um")
    shaft_mach_min_um = _require_finite(shaft_mach_min_um, "shaft_mach_min_um")
    shaft_mach_max_um = _require_finite(shaft_mach_max_um, "shaft_mach_max_um")
    oxide_total_min_um = _require_finite(oxide_total_min_um, "oxide_total_min_um", non_negative=True)
    oxide_total_max_um = _require_finite(oxide_total_max_um, "oxide_total_max_um", non_negative=True)
    k_tim_W_mK = _require_finite(k_tim_W_mK, "k_tim_W_mK", positive=True)

    if hole_mach_min_um > hole_mach_max_um:
        raise ValueError(f"Inverted hole tolerance: min {hole_mach_min_um} > max {hole_mach_max_um}")
    if shaft_mach_min_um > shaft_mach_max_um:
        raise ValueError(f"Inverted shaft tolerance: min {shaft_mach_min_um} > max {shaft_mach_max_um}")
    if oxide_total_min_um > oxide_total_max_um:
        raise ValueError(f"Inverted oxide thickness range: min {oxide_total_min_um} > max {oxide_total_max_um}")

    h_mean = 0.5 * (hole_mach_min_um + hole_mach_max_um)
    h_tol = 0.5 * (hole_mach_max_um - hole_mach_min_um)
    s_mean = 0.5 * (shaft_mach_min_um + shaft_mach_max_um)
    s_tol = 0.5 * (shaft_mach_max_um - shaft_mach_min_um)

    # 50% outward growth per side => diametral change 2 * (0.5 * t_ox) = t_ox per part
    ox_dia_mean = 0.5 * (oxide_total_min_um + oxide_total_max_um)
    ox_dia_tol = 0.5 * (oxide_total_max_um - oxide_total_min_um)

    c_mean = h_mean - s_mean - 2.0 * ox_dia_mean
    t_wc = h_tol + s_tol + 2.0 * ox_dia_tol
    t_rss = math.hypot(h_tol, s_tol, ox_dia_tol, ox_dia_tol)
    if not (math.isfinite(c_mean) and math.isfinite(t_wc) and math.isfinite(t_rss)):
        raise ValueError("Derived clearance stack overflowed or is non-finite")
    ox_var_share_pct = 0.0 if t_rss == 0.0 else 100.0 * (2.0 * ((ox_dia_tol / t_rss) ** 2))

    radial_gap_mean_m = max(c_mean / 2.0, 2.0) * 1e-6
    area_m2 = math.pi * (nom_dia_mm * 1e-3) * (fit_len_mm * 1e-3)
    if not math.isfinite(area_m2) or area_m2 <= 0.0:
        raise ValueError(
            f"Derived contact area underflowed or is invalid for dia={nom_dia_mm} mm, len={fit_len_mm} mm"
        )
    denom_tim = k_tim_W_mK * area_m2
    denom_air = 0.026 * area_m2
    if not (math.isfinite(denom_tim) and denom_tim > 0.0 and math.isfinite(denom_air) and denom_air > 0.0):
        raise ValueError("Derived thermal resistance denominator underflowed or is non-finite")
    r_th_tim = radial_gap_mean_m / denom_tim
    r_th_air = radial_gap_mean_m / denom_air
    if not (math.isfinite(r_th_tim) and math.isfinite(r_th_air)):
        raise ValueError("Derived thermal resistance overflowed or is non-finite")

    return {
        "check": "anodize-fit",
        "clearance_um": {
            "mean": round(c_mean, 2),
            "WC_range": [round(c_mean - t_wc, 2), round(c_mean + t_wc, 2)],
            "RSS_range": [round(c_mean - t_rss, 2), round(c_mean + t_rss, 2)],
            "oxide_variance_share_pct": round(ox_var_share_pct, 1),
            "zero_interference_WC": (c_mean - t_wc) >= 0.0,
        },
        "thermal_resistance_K_W": {
            "with_TIM": round(r_th_tim, 4),
            "dry_air_gap": round(r_th_air, 4),
        },
    }


def calc_thermal_bow(
    span_mm: float,
    height_mm: float,
    dT_z_K: float,
    wd_mm: float = 100.0,
    metal_key: str = "Al_6061_T6",
) -> Dict[str, Any]:
    """Estimate housing asymmetric vertical temperature-gradient bow Tilt Y (mrad / ″) and WD drift (μm).

    :param span_mm: Effective heated housing cantilever span (mm).
    :param height_mm: Housing section height H_Z (mm).
    :param dT_z_K: Top-to-bottom vertical temperature gradient across housing (K).
    :param wd_mm: Target working distance (mm).
    :param metal_key: Key in metals section of optomech_pof_materials.json.
    """
    span_mm = _require_finite(span_mm, "span_mm", positive=True)
    height_mm = _require_finite(height_mm, "height_mm", positive=True)
    dT_z_K = _require_finite(dT_z_K, "dT_z_K")
    wd_mm = _require_finite(wd_mm, "wd_mm", non_negative=True)

    db = load_materials()
    if metal_key not in db["metals"]:
        raise KeyError(f"Unknown metal_key {metal_key!r}; available: {sorted(db['metals'])}")
    metal = db["metals"][metal_key]
    kappa_per_mm = (metal["cte_ppm_K"] * 1e-6) * dT_z_K / height_mm
    tilt_mrad = kappa_per_mm * span_mm * 1000.0
    drift_wd_um = wd_mm * tilt_mrad
    return {
        "check": "thermal-bow",
        "inputs": {"span_mm": span_mm, "height_mm": height_mm, "dT_z_K": dT_z_K, "wd_mm": wd_mm, "metal": metal["name"]},
        "results": {
            "tilt_Y_mrad": round(tilt_mrad, 4),
            "tilt_Y_arcsec": round(tilt_mrad * MRAD_TO_ARCSEC, 2),
            "wd_drift_Z_um": round(drift_wd_um, 2),
        },
    }


def run_self_test() -> int:
    """Verify all 4 PoF calculators plus zero-dT and invalid-input negative gates."""
    r1 = calc_brittle_s1(span_mm=23.0, t0_c=25.0, t_cold_c=-40.0, bond_gap_um=250.0)
    r2 = calc_adhesive_shift(gap_um=225.0, lever_arm_mm=8.0)
    r3 = calc_anodize_fit(11.0, 15.0, 24.0, 42.0, -16.0, -5.0, 8.0, 14.0)
    r4 = calc_thermal_bow(span_mm=40.0, height_mm=14.0, dT_z_K=2.5, wd_mm=100.0)
    assert r1["results"]["pass_SF_1_5"] is True, r1
    assert r2["symmetric_dual_cure"]["decenter_um"] < 2.0, r2
    assert r3["clearance_um"]["zero_interference_WC"] is True, r3
    assert r4["results"]["tilt_Y_mrad"] > 0.0, r4

    # Edge case: dT == 0 must not raise ZeroDivisionError and must mark SF as N/A
    r1_zero = calc_brittle_s1(span_mm=23.0, t0_c=25.0, t_cold_c=25.0, bond_gap_um=250.0)
    assert r1_zero["results"]["free_thermal_mismatch_total_um"] == 0.0
    assert r1_zero["results"]["flex_SF"] is None and r1_zero["results"]["pass_SF_1_5"] is True

    # Negative tests: inverted tolerances, zero bond gap, NaN
    for fn, label in [
        (lambda: calc_anodize_fit(10, 10, 20, -10, 0, 0, 0, 0), "inverted hole tol"),
        (lambda: calc_anodize_fit(10, 10, 0, 10, 5, -5, 0, 0), "inverted shaft tol"),
        (lambda: calc_anodize_fit(10, 10, 0, 10, -5, 0, 10, 5), "inverted oxide range"),
        (lambda: calc_brittle_s1(23.0, 25.0, -40.0, 0.0), "zero bond gap"),
        (lambda: calc_thermal_bow(float("nan"), 10.0, 2.0), "NaN span"),
    ]:
        try:
            fn()
            raise AssertionError(f"Expected ValueError for {label}")
        except ValueError:
            pass

    print(json.dumps({"self_test": "PASS", "brittle_s1": r1["results"], "adhesive_shift": r2["symmetric_dual_cure"], "anodize_fit": r3["clearance_um"], "thermal_bow": r4["results"], "zero_dT_ok": True, "negative_gates": 5}, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Opto-Mechanical PoF Analytical Calculator for DFMEA")
    sub = parser.add_subparsers(dest="cmd")
    sub.add_parser("self-test", help="Run 4-calculator verification against reference parameters")

    p1 = sub.add_parser("brittle-s1", help="Cold-soak ΔCTE & brittle glass S1 check")
    p1.add_argument("--span-mm", type=float, required=True)
    p1.add_argument("--t0", type=float, default=25.0)
    p1.add_argument("--t-cold", type=float, default=-40.0)
    p1.add_argument("--gap-um", type=float, required=True)
    p1.add_argument("--metal", default="Al_6061_T6")
    p1.add_argument("--glass", default="H_K9L_NBK7")
    p1.add_argument("--g-adh", type=float, default=1.25)

    p2 = sub.add_parser("adhesive-shift", help="Thick alignment gap curing pull-off Decenter & Tilt")
    p2.add_argument("--gap-um", type=float, required=True)
    p2.add_argument("--lever-mm", type=float, required=True)
    p2.add_argument("--budget-um", type=float, default=15.0)

    p3 = sub.add_parser("anodize-fit", help="Anodizing film thickness WC/RSS fit & TIM R_th")
    p3.add_argument("--dia-mm", type=float, required=True)
    p3.add_argument("--len-mm", type=float, required=True)
    p3.add_argument("--h-min", type=float, required=True)
    p3.add_argument("--h-max", type=float, required=True)
    p3.add_argument("--s-min", type=float, required=True)
    p3.add_argument("--s-max", type=float, required=True)
    p3.add_argument("--ox-min", type=float, default=8.0)
    p3.add_argument("--ox-max", type=float, default=14.0)

    p4 = sub.add_parser("thermal-bow", help="Housing asymmetric thermal bow Tilt Y & WD drift")
    p4.add_argument("--span-mm", type=float, required=True)
    p4.add_argument("--height-mm", type=float, required=True)
    p4.add_argument("--dt-z", type=float, required=True)
    p4.add_argument("--wd-mm", type=float, default=100.0)

    args = parser.parse_args()
    if args.cmd in (None, "self-test"):
        return run_self_test()
    try:
        if args.cmd == "brittle-s1":
            res = calc_brittle_s1(args.span_mm, args.t0, args.t_cold, args.gap_um, args.metal, args.glass, args.g_adh)
        elif args.cmd == "adhesive-shift":
            res = calc_adhesive_shift(args.gap_um, args.lever_mm, budget_um=args.budget_um)
        elif args.cmd == "anodize-fit":
            res = calc_anodize_fit(args.dia_mm, args.len_mm, args.h_min, args.h_max, args.s_min, args.s_max, args.ox_min, args.ox_max)
        else:
            res = calc_thermal_bow(args.span_mm, args.height_mm, args.dt_z, args.wd_mm)
    except (ValueError, KeyError, OverflowError, ZeroDivisionError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
