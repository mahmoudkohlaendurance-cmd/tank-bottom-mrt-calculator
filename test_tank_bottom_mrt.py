#!/usr/bin/env python3
"""Tests for tank_bottom_mrt.py. Run:  python test_tank_bottom_mrt.py

CASES is also used by build_workbook.py to fill the Tests sheet of the workbook,
so the script and the workbook are checked against the same invented cases.
All data are invented.
"""
import unittest

import tank_bottom_mrt as m

E = m.EXAMPLE_COMMON
Z = {z["name"]: z for z in m.EXAMPLE_ZONES}


def case(label, common_over, zone, exp_mrt, exp_limit, exp_verdict):
    c = {**E, **common_over, **zone}
    return dict(label=label, kw=c, exp_mrt=exp_mrt, exp_limit=exp_limit, exp_verdict=exp_verdict)


CASES = [
    case("T1 unrepaired, no CP, 2.54 mm limit", {}, Z["1 General, unrepaired"], 1.0, 2.54, "FAIL"),
    case("T2 repaired, patch 6.0 on RTbc 4.0", {}, Z["2 Repaired (patch)"], 8.0, 2.54, "PASS"),
    case("T3 MFL threshold 4.8 (Note 1)", {}, Z["3 MFL threshold (Note 1)"], 3.6, 2.54, "PASS"),
    case("T4 critical zone, 2018 wording", {}, Z["4 Critical zone, 2018 text"], 3.6, 4.0, "FAIL"),
    case("T5 annular plate, Table 4.5 min 4.32 mm", {}, Z["5 Annular plate"], 3.6, 4.32, "FAIL"),
    case("T6 critical zone, 2023 wording (3 mm)", {"edition": "2023"}, Z["4 Critical zone, 2018 text"], 3.6, 3.0, "PASS"),
    case("T7 effective CP, UPr = 0", {"cp": True}, Z["1 General, unrepaired"], 3.0, 2.54, "PASS"),
    case("T8 inch input (same physics as T1)", {"units": "in", "mfl": 0.192, "D": 98.425, "H": 39.37},
         dict(name="T8", zone_type="Bottom plate", t0=0.320, RTip=0.240, RTbc=0.160, coating_life=0),
         1.016, 2.54, "FAIL"),
    case("T9 annular SG>=1, API 650 Table 5.1 input 6.0", {"sg": 1.05, "t51": 6.0, "mfl_scanned": False},
         Z["5 Annular plate"], 3.8, 6.0, "FAIL"),
    case("T10 annular, Table 4.5 interpolated on stress",
         {"units": "in", "interpolate": True, "mfl_scanned": False, "D": 100, "H": 55.8, "t_shell": 0.5,
          "tmin_shell": 0.5, "table44": "With detection/containment"},
         dict(name="T10", zone_type="Annular plate", t0=0.32, RTip=0.32, RTbc=0.235, coating_life=15),
         4.8895, 4.692, "PASS"),
    case("T11 same as T10, step (no interpolation)",
         {"units": "in", "interpolate": False, "mfl_scanned": False, "D": 100, "H": 55.8, "t_shell": 0.5,
          "tmin_shell": 0.5, "table44": "With detection/containment"},
         dict(name="T11", zone_type="Annular plate", t0=0.32, RTip=0.32, RTbc=0.235, coating_life=15),
         4.8895, 5.08, "FAIL"),
]


class TestMRT(unittest.TestCase):
    def test_cases(self):
        for c in CASES:
            with self.subTest(c["label"]):
                r = m.compute_zone(**c["kw"])
                self.assertEqual(r["verdict"], c["exp_verdict"])
                self.assertAlmostEqual(r["mrt_mm"], c["exp_mrt"], delta=0.005)
                self.assertAlmostEqual(r["limit_mm"], c["exp_limit"], delta=0.01)

    def test_table45_si_matches_usc(self):
        for i in range(5):
            for j in range(4):
                self.assertAlmostEqual(m.T45_MM[i][j], m.T45_IN[i][j] * 25.4, delta=0.03)

    def test_zero_rate_no_limit(self):
        r = m.compute_zone(**{**E, "cp": True, "coating_life": 15, "t0": 8, "RTip": 8, "RTbc": 5,
                              "zone_type": "Bottom plate"})
        self.assertIsNone(r["life_max"])

    def test_remaining_life(self):
        r = m.compute_zone(**{**E, **Z["1 General, unrepaired"]})
        self.assertAlmostEqual(r["life_max"], (4.0 - 2.54) / 0.30, places=6)

    def test_missing_input(self):
        r = m.compute_zone(**{**E, **Z["4 Critical zone, 2018 text"], "tmin_shell": None})
        self.assertEqual(r["verdict"], "INPUT NEEDED")

    def test_stress_above_table(self):
        r = m.compute_zone(**{**E, **Z["5 Annular plate"], "H": 80, "t_shell": 8})
        self.assertEqual(r["verdict"], "NOT COVERED")

    def test_interval_cap(self):
        r = m.compute_zone(**{**E, **Z["3 MFL threshold (Note 1)"], "Or": 25})
        self.assertTrue(r["interval"].startswith("EXCEEDS"))

    def test_isolated_pitting_flag_2023(self):
        r = m.compute_zone(**{**E, "edition": "2023", **Z["4 Critical zone, 2018 text"], "isolated_ok": True})
        self.assertEqual(r["governing"], "Table 4.4")

    def test_table45_strict_stress_bounds(self):
        """Column headings are strict '<'. Equality steps to the next column."""
        t = 16.0  # first row, t <= 19 mm
        self.assertAlmostEqual(m.table45_mm(t, 167.9, False), 4.32)
        self.assertAlmostEqual(m.table45_mm(t, 168.0, False), 5.08)
        self.assertAlmostEqual(m.table45_mm(t, 186.0, False), 5.84)
        self.assertAlmostEqual(m.table45_mm(t, 205.0, False), 7.62)
        self.assertIsNone(m.table45_mm(t, 223.0, False))
        self.assertIsNone(m.table45_mm(t, 230.0, False))

    def test_usc_critical_zone_floor(self):
        """0.10 in. floor in USC; 2.5 mm floor in SI, when that floor governs."""
        common = dict(
            edition="2018", age=20, Or=10, table44="With detection/containment",
            zone_type="Critical zone", mfl_scanned=False, ca_orig=0, coating_life=0,
        )
        usc = m.compute_zone(**{
            **common, "units": "in", "t0": 0.15, "RTip": 0.12, "RTbc": 0.12, "tmin_shell": 0.50,
        })
        self.assertAlmostEqual(usc["cz_limit_mm"], 0.10 * m.IN, places=6)
        self.assertAlmostEqual(usc["limit_mm"], 0.10 * m.IN, places=6)
        si = m.compute_zone(**{
            **common, "units": "mm", "t0": 3.81, "RTip": 3.0, "RTbc": 3.0, "tmin_shell": 12.7,
        })
        self.assertAlmostEqual(si["cz_limit_mm"], 2.5, places=6)
        self.assertAlmostEqual(si["limit_mm"], 2.5, places=6)

    def test_annular_note_splits_seismic_and_settlement(self):
        r = m.compute_zone(**{**E, **Z["5 Annular plate"]})
        self.assertIn(
            "Annular plate: seismic evaluation is not covered (4.4.6.4); "
            "foundation settlement is not covered (Table 4.5 note and Annex B).",
            r["notes"],
        )
        self.assertEqual(
            m.CHECKLIST,
            "Not calculated here: settlement (Annex B), critical-zone patch limits "
            "(9.11.1.1 / 9.11.1.2), leak detection verification, CP survey.",
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
