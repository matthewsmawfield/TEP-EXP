"""Regression tests for TEP-EXP fibre-link open-path physics (#121) and MEO triangle-holonomy consistency (#122)."""

from __future__ import annotations

import json
import math
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def test_fibre_link_open_path_not_misclassified_as_closed_loop_cancellation():
    redshift_html = (ROOT / "site/components/4_redshift_tests.html").read_text()
    assert "cancels around the closed round-trip path" not in redshift_html
    assert "Any prediction that distinguishes GR from TEP" not in redshift_html
    assert "does <em>not</em> cancel endpoint proper-frequency differences" in redshift_html
    assert "7.63" in redshift_html and "9.4\\times 10^{-4}" in redshift_html

    disc_html = (ROOT / "site/components/9_discriminating_tests.html").read_text()
    assert "Open-Path Conformal Mapping" in disc_html
    assert "Closed-Loop Synchronization Holonomy" in disc_html


def test_meo_holonomy_benchmarks_exact_geometry_and_zero_stale_artifacts():
    data = json.loads((ROOT / "results/meo_holonomy_benchmarks.json").read_text())
    b = data["benchmarks"]

    # Paper 0 R6 reference geometry reproduces 4.330056e-13 s one-oriented and 8.660112e-13 s diff
    r6 = b["paper0_R6_reference_2000km_60deg"]
    assert math.isclose(r6["one_orientation_abs_H_s"], 4.3300560635264217e-13, rel_tol=1e-9)
    assert math.isclose(r6["direction_reversed_estimator_abs_H_diff_s"], 2.0 * r6["one_orientation_abs_H_s"], rel_tol=1e-12)
    assert abs(r6["exact_connection_s0_1_control_s"]) < 1e-22

    # Proposed 20,000 km MEO geometry (1,000 - 3,000 km arc)
    m1 = b["MEO_20000km_1000km_arc"]
    m2 = b["MEO_20000km_2000km_arc"]
    m3 = b["MEO_20000km_3000km_arc"]
    assert 82000.0 < m1["geometry"]["six_link_path_km"] < 82200.0
    assert 86800.0 < m3["geometry"]["six_link_path_km"] < 87000.0
    assert 0.273 < m1["geometry"]["six_link_light_time_s"] < 0.275
    assert 0.289 < m3["geometry"]["six_link_light_time_s"] < 0.291
    assert math.isclose(m1["direction_reversed_estimator_abs_H_diff_s"], 1.8322785359e-13, rel_tol=1e-6)
    assert math.isclose(m2["direction_reversed_estimator_abs_H_diff_s"], 7.2728935906e-13, rel_tol=1e-6)
    assert math.isclose(m3["direction_reversed_estimator_abs_H_diff_s"], 1.6154987940e-12, rel_tol=1e-6)
    for cfg in (m1, m2, m3):
        assert abs(cfg["exact_connection_s0_1_control_s"]) < 1e-22
        assert cfg["quadrature_diff_128_vs_256_s"] < 1e-22
        assert math.isclose(cfg["null_100as_B0_bound_diff_estimator"], 1e-16 / cfg["direction_reversed_estimator_abs_H_diff_s"], rel_tol=1e-12)

    # Stale 6e5 as, 1.7e-4, and 120,000-150,000 km artifacts must be completely purged from 9_discriminating_tests.html
    disc_html = (ROOT / "site/components/9_discriminating_tests.html").read_text()
    assert "6\\times10^{5}" not in disc_html
    assert "1.7\\times10^{-4}" not in disc_html
    assert "120,000" not in disc_html
    assert "0.274" in disc_html and "0.290" in disc_html
    assert "6.19\\times 10^{-5}" in disc_html
