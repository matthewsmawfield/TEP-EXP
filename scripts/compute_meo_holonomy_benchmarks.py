#!/usr/bin/env python3
"""Recompute Paper 0 triangle-holonomy benchmarks for both the Paper 0 reference
geometry (2,000 km altitude, 60 deg separation) and the TEP-EXP proposed MEO
configurations (20,000 km altitude, 1,000–3,000 km ground-station surface
separations).

Imports Paper 0's exact Gauss-Legendre implementations (`step_15_holonomy_amplitude.py`
and `step_88_microscopic_disformal_eft_closure.py`) so the conditional R6 reduced-connection
benchmark, the Gauss-flux Z(xi)^-1-dressed two-branch evaluation, and the nonphysical
algebraic-depth-proxy diagnostic are provenance-pinned.
"""

from __future__ import annotations

import hashlib
import json
import math
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TEP_ROOT = ROOT.parent / "TEP"
TEP_STEPS = TEP_ROOT / "scripts" / "steps"
sys.path.insert(0, str(TEP_STEPS))

import numpy as np  # noqa: E402
import step_15_holonomy_amplitude as s15  # noqa: E402
import step_88_microscopic_disformal_eft_closure as s88  # noqa: E402


def geometry_metrics(alt_m: float, lon_deg: float) -> dict[str, float]:
    A, S, B, angle = s15.triangle(alt_m=alt_m, lonB_deg=lon_deg)
    leg_AS = float(np.linalg.norm(S - A))
    leg_SB = float(np.linalg.norm(B - S))
    arc_BA = float(s15.R_E * angle)
    one_loop_m = leg_AS + leg_SB + arc_BA
    two_dir_six_links_m = 2.0 * one_loop_m
    return {
        "satellite_altitude_km": alt_m / 1e3,
        "ground_separation_deg": lon_deg,
        "ground_surface_arc_km": arc_BA / 1e3,
        "slant_leg_AS_km": leg_AS / 1e3,
        "slant_leg_SB_km": leg_SB / 1e3,
        "one_loop_path_km": one_loop_m / 1e3,
        "six_link_path_km": two_dir_six_links_m / 1e3,
        "one_loop_light_time_s": one_loop_m / s15.C_SI,
        "six_link_light_time_s": two_dir_six_links_m / s15.C_SI,
    }


def evaluate_config(label: str, alt_m: float, lon_deg: float, threshold: float) -> dict:
    geom = geometry_metrics(alt_m, lon_deg)
    h_fwd_128, _ = s15.loop_holonomy(1.0, threshold, s15.H0, alt_m=alt_m, lonB_deg=lon_deg, npts=128, reverse=False)
    h_fwd_256, legs = s15.loop_holonomy(1.0, threshold, s15.H0, alt_m=alt_m, lonB_deg=lon_deg, npts=256, reverse=False)
    h_rev_256, _ = s15.loop_holonomy(1.0, threshold, s15.H0, alt_m=alt_m, lonB_deg=lon_deg, npts=256, reverse=True)
    h_exact_256, _ = s15.loop_holonomy(1.0, threshold, s15.H0, alt_m=alt_m, lonB_deg=lon_deg, npts=256, s0=1.0, reverse=False)

    # Operational direction-reversed difference estimator (Section 8.2.1):
    # H_raw = oint_cw Delta - oint_ccw Delta => H_resid = H_fwd - H_rev = 2 * H_fwd
    h_diff = h_fwd_256 - h_rev_256
    abs_h_one = abs(h_fwd_256)
    abs_h_diff = abs(h_diff)
    t_one = geom["one_loop_light_time_s"]
    t_six = geom["six_link_light_time_s"]

    # Falsification conversions: linear in |B0|
    # (a) 100 as (1e-16 s) absolute null threshold on direction-reversed estimator H_resid
    b0_bound_100as_diff = 1e-16 / abs_h_diff
    b0_bound_100as_one = 1e-16 / abs_h_one
    # (b) 1e-18 and 1e-19 fractional null thresholds: |H_resid| / T_loop < f
    frac_diff_at_b0_1 = abs_h_diff / t_six
    frac_one_at_b0_1 = abs_h_one / t_one
    b0_bound_1e18_frac_diff = 1e-18 / frac_diff_at_b0_1
    b0_bound_1e18_frac_one = 1e-18 / frac_one_at_b0_1
    b0_bound_1e19_frac_diff = 1e-19 / frac_diff_at_b0_1
    b0_bound_1e19_frac_one = 1e-19 / frac_one_at_b0_1

    # Direct Z(xi)^-1-dressed two-branch evaluation (Paper 0 Step 88 / R22):
    t_six_exact = (2.0 * geom["one_loop_path_km"] * 1.0e3) / s88.C_SI
    h_dressed_gauss, legs_dressed_gauss = s88.direct_two_branch_triangle_holonomy(
        B0=1.0,
        alt_m=alt_m,
        lonB_deg=lon_deg,
        npts=256,
        gradient_mode="gauss_flux",
        return_parts=True,
    )
    h_dressed_proxy, legs_dressed_proxy = s88.direct_two_branch_triangle_holonomy(
        B0=1.0,
        alt_m=alt_m,
        lonB_deg=lon_deg,
        npts=256,
        gradient_mode="algebraic_proxy",
        return_parts=True,
    )
    abs_h_dressed = abs(h_dressed_gauss)
    abs_h_dressed_diff = 2.0 * abs_h_dressed
    abs_h_proxy_diff = 2.0 * abs(h_dressed_proxy)

    return {
        "label": label,
        "geometry": geom,
        "one_orientation_H_s": h_fwd_256,
        "one_orientation_abs_H_s": abs_h_one,
        "one_orientation_abs_H_as": abs_h_one * 1e18,
        "reversed_orientation_H_s": h_rev_256,
        "orientation_reversal_residual_s": abs(h_fwd_256 + h_rev_256),
        "quadrature_diff_128_vs_256_s": abs(h_fwd_256 - h_fwd_128),
        "exact_connection_s0_1_control_s": h_exact_256,
        "direction_reversed_estimator_H_diff_s": h_diff,
        "direction_reversed_estimator_abs_H_diff_s": abs_h_diff,
        "direction_reversed_estimator_abs_H_diff_as": abs_h_diff * 1e18,
        "fractional_one_orientation_at_B0_1": frac_one_at_b0_1,
        "fractional_diff_estimator_at_B0_1": frac_diff_at_b0_1,
        "null_100as_B0_bound_diff_estimator": b0_bound_100as_diff,
        "null_100as_B0_bound_one_orientation": b0_bound_100as_one,
        "null_1e18_fractional_B0_bound_diff_estimator": b0_bound_1e18_frac_diff,
        "null_1e18_fractional_B0_bound_one_orientation": b0_bound_1e18_frac_one,
        "null_1e19_fractional_B0_bound_diff_estimator": b0_bound_1e19_frac_diff,
        "null_1e19_fractional_B0_bound_one_orientation": b0_bound_1e19_frac_one,
        "legs_s": {k: v / s15.C_SI for k, v in legs.items()},
        "direct_two_branch_Z_dressed_B0_1": {
            "one_orientation_H_gauss_flux_s": float(h_dressed_gauss),
            "one_orientation_abs_H_gauss_flux_s": float(abs_h_dressed),
            "one_orientation_abs_H_gauss_flux_as": float(abs_h_dressed * 1e18),
            "direction_reversed_abs_H_gauss_flux_s": float(abs_h_dressed_diff),
            "direction_reversed_abs_H_gauss_flux_as": float(abs_h_dressed_diff * 1e18),
            "fractional_diff_estimator_gauss_flux": float(abs_h_dressed_diff / t_six_exact),
            "equivalent_undressed_R6_B0_for_same_amplitude": float(abs_h_dressed / abs_h_one),
            "legs_gauss_flux_s": legs_dressed_gauss,
            "algebraic_proxy_diagnostic": {
                "one_orientation_H_s": float(h_dressed_proxy),
                "direction_reversed_abs_H_s": float(abs_h_proxy_diff),
                "direction_reversed_abs_H_as": float(abs_h_proxy_diff * 1e18),
                "fractional_diff_estimator": float(abs_h_proxy_diff / t_six_exact),
                "legs_s": legs_dressed_proxy,
            },
        },
    }


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def git_head(path: Path) -> str | None:
    try:
        return (
            subprocess.check_output(["git", "-C", str(path), "rev-parse", "HEAD"], stderr=subprocess.DEVNULL)
            .decode("utf-8")
            .strip()
        )
    except Exception:
        return None


def main() -> None:
    threshold = 0.5 * float(s15.u_field(np.array([[s15.R_E, 0.0, 0.0]]))[0])
    configs = [
        ("paper0_R6_reference_2000km_60deg", 2.0e6, 60.0),
        ("MEO_20000km_1000km_arc", 20.0e6, math.degrees(1.0e6 / s15.R_E)),
        ("MEO_20000km_2000km_arc", 20.0e6, math.degrees(2.0e6 / s15.R_E)),
        ("MEO_20000km_3000km_arc", 20.0e6, math.degrees(3.0e6 / s15.R_E)),
    ]
    benchmarks = {label: evaluate_config(label, alt, lon, threshold) for label, alt, lon in configs}
    s88_json_path = TEP_ROOT / "results" / "step_88_microscopic_disformal_eft_closure.json"
    s88_json = json.loads(s88_json_path.read_text())
    payload = {
        "source_model": (
            "TEP/scripts/steps/step_15_holonomy_amplitude.py (Paper 0 Appendix E R6 conditional "
            "reduced-connection diagnostic) + TEP/scripts/steps/step_88_microscopic_disformal_eft_closure.py "
            "(Paper 0 Appendix E R22 Z(xi)^-1-dressed two-branch evaluation with the canonical Gauss-flux gradient)"
        ),
        "status": (
            "R6 values are conditional reduced-connection diagnostics; R22 values are direct Z(xi)^-1-dressed "
            "two-branch EFT benchmark evaluations using the Gauss-flux gradient and a conditional local "
            "depth proxy for the envelope, with the algebraic-proxy derivative retained only as a diagnostic"
        ),
        "estimator_convention": "H_raw = oint_cw Delta_ij - oint_ccw Delta_ji = 2 * H_one_orientation (for T-odd circulation H_ccw = -H_cw); both one-orientation H_cw and full direction-reversed H_resid = H_cw - H_ccw are tabulated explicitly",
        "normalization_B0": 1.0,
        "u_thresh": threshold,
        "paper0_provenance": {
            "paper0_doi": "10.5281/zenodo.16921911",
            "paper0_git_head": git_head(TEP_ROOT),
            "step_15_script_sha256": sha256_file(TEP_STEPS / "step_15_holonomy_amplitude.py"),
            "step_15_results_sha256": sha256_file(TEP_ROOT / "results" / "step_15_holonomy_amplitude.json"),
            "step_88_script_sha256": sha256_file(TEP_STEPS / "step_88_microscopic_disformal_eft_closure.py"),
            "step_88_results_sha256": sha256_file(s88_json_path),
            "this_script_sha256": sha256_file(Path(__file__)),
            "undressed_cassini_doppler_max_B0": float(
                s88_json["single_scale_eft_identification"]["undressed_Z_eq_1_control_cassini_doppler_max_B0"]
            ),
        },
        "zero_parameter_B0_eq_0_reciprocal_cmb_floor": s88_json["zero_parameter_B0_eq_0_reciprocal_cmb_holonomy_floor"],
        "benchmarks": benchmarks,
    }
    out_dir = ROOT / "results"
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "meo_holonomy_benchmarks.json"
    out_path.write_text(json.dumps(payload, indent=2) + "\n")
    print(json.dumps(payload, indent=2))


if __name__ == "__main__":
    main()
