#!/usr/bin/env python3
"""Tank bottom MRT calculator (API 653, 4.4.5.1 / Table 4.4 / 4.4.5.4 / 4.4.6).

EDUCATIONAL TOOL. Does not replace a qualified API 653 inspector or the code.
Verify every result against the current edition.

Single file, standard library only. Use from the command line or import
``compute_zone`` / ``compute_zones``.

Internal unit is mm. Inputs may be given in mm or in. (``units``); lengths D and
H are m or ft. Results are returned in both mm and in.

Code basis (API 653 5th Ed. Nov 2014 with Add. 1 to 4, Add. 4 July 2025;
the '2023' wording = Add. 3 text, unchanged in Add. 4; '2018' = Add. 1 and 2 text):
  4.4.5.1  MRT = min(RTbc, RTip) - Or*(StPr + UPr), incl. Note 1
  Table 4.4  0.10 in. (2.54 mm) / 0.05 in. (1.27 mm) minimum at next inspection
  4.4.5.4  critical zone (3.11: within 75 mm / 3 in. of the inside shell edge)
  4.4.6    annular plate, Table 4.5 (SG < 1.0), API 650 Table 5.1a/5.1b (SG >= 1.0)
  6.4.2    interval caps (20 y / 30 y with release prevention barrier)
NOT calculated: settlement (Annex B), critical-zone patch limits (9.11.1.1 / 9.11.1.2),
leak detection verification, CP survey.
"""
import argparse
import json
import sys

NOTICE = ("Educational tool. Does not replace a qualified API 653 inspector or "
          "the code. Verify every result against the current edition.")

IN = 25.4  # mm per in.

# Table 4.5a (SI), product SG < 1.0, thickness in mm.
# Rows: first shell course thickness t as constructed (mm), upper bounds 19, 25, 32, 38, above.
# Columns: shell stress upper bounds (MPa) 168, 186, 205, 223.
T45_T_BOUNDS = (19.0, 25.0, 32.0, 38.0)
T45_S_BOUNDS = (168.0, 186.0, 205.0, 223.0)
T45_MM = (
    (4.32, 5.08, 5.84, 7.62),
    (4.32, 5.59, 7.88, 9.65),
    (4.32, 6.60, 9.65, 12.19),
    (5.59, 8.64, 11.94, 14.99),
    (6.86, 10.16, 13.46, 17.27),
)
# Table 4.5b (USC), in. - kept for the cross-check in the test suite.
T45_IN = (
    (0.17, 0.20, 0.23, 0.30),
    (0.17, 0.22, 0.31, 0.38),
    (0.17, 0.26, 0.38, 0.48),
    (0.22, 0.34, 0.47, 0.59),
    (0.27, 0.40, 0.53, 0.68),
)
PSI_TO_MPA = 0.00689476

T44_NONE, T44_DETECT, T44_LINING = "none", "detect", "lining"
T44_LABELS = {
    "No detection/containment": T44_NONE,
    "With detection/containment": T44_DETECT,
    "Reinforced lining (API 652)": T44_LINING,
}
T44_LIMIT_MM = {T44_NONE: 2.54, T44_DETECT: 1.27, T44_LINING: 1.27}
CZ_FLOOR_MM = 2.5  # 4.4.5.4 "not less than 2.5 mm (0.10 in.)"

TYPES = ("Bottom plate", "Critical zone", "Annular plate")


def _yes(v):
    if isinstance(v, str):
        return v.strip().lower() in ("yes", "y", "true", "1")
    return bool(v)


def table45_mm(t_shell_mm, stress_mpa, interpolate=False):
    """Table 4.5 annular plate thickness (mm). None if stress is above the table."""
    row = sum(1 for b in T45_T_BOUNDS if t_shell_mm > b)
    # Table headings are strict "<". Equality belongs in the next column, and
    # stress at the top bound is outside the table.
    if stress_mpa >= T45_S_BOUNDS[-1]:
        return None
    col = sum(1 for b in T45_S_BOUNDS[:-1] if stress_mpa >= b)  # 0..3
    v_hi = T45_MM[row][col]
    if not interpolate or col == 0:
        return v_hi
    v_lo, s_lo, s_hi = T45_MM[row][col - 1], T45_S_BOUNDS[col - 1], T45_S_BOUNDS[col]
    return v_lo + (v_hi - v_lo) * (stress_mpa - s_lo) / (s_hi - s_lo)


def shell_stress_mpa(D_m, H_m, t_shell_mm):
    """Note b of Table 4.5: 2.34*D*(H-1)/t, D and H in ft, t in in., result psi -> MPa."""
    D_ft, H_ft, t_in = D_m / 0.3048, H_m / 0.3048, t_shell_mm / IN
    return 2.34 * D_ft * (H_ft - 1.0) / t_in * PSI_TO_MPA


def _blank(v):
    return v is None or v == ""


def compute_zone(
    *, units="mm", edition="2023", age=None, Or=None,
    table44="No detection/containment", cp=False,
    mfl_scanned=False, mfl=None,
    zone_type="Bottom plate", name="",
    t0=None, RTip=None, RTbc=None, coating_life=0.0,
    repaired=False, patch=0.0, repaired_rate=None, isolated_ok=False,
    D=None, H=None, t_shell=None, tmin_shell=None, sg=None,
    ca_orig=0.0, t650=6.0, ca_annular=0.0, t51=None,
    interpolate=False, rpb=False, interval_type="Subsequent",
):
    """Evaluate one zone. Thickness inputs and rates in ``units`` (mm or in.),
    D and H in m (units=mm) or ft (units=in.). Returns a dict (mm and in. values)."""
    if units not in ("mm", "in"):
        raise ValueError("units must be 'mm' or 'in'")
    if str(edition) not in ("2023", "2018"):
        raise ValueError("edition must be '2023' or '2018'")
    if zone_type not in TYPES:
        raise ValueError("zone_type must be one of %s" % (TYPES,))
    t44 = T44_LABELS.get(table44, table44)
    if t44 not in T44_LIMIT_MM:
        raise ValueError("table44 not recognised: %r" % (table44,))
    edition = str(edition)
    f = IN if units == "in" else 1.0           # thickness / rate factor to mm
    g = 0.3048 if units == "in" else 1.0       # length factor to m
    cp, mfl_scanned = _yes(cp), _yes(mfl_scanned)
    repaired, isolated_ok = _yes(repaired), _yes(isolated_ok)
    interpolate, rpb = _yes(interpolate), _yes(rpb)

    mm = lambda v: None if _blank(v) else float(v) * f
    t0m, ripm, rbcm = mm(t0), mm(RTip), mm(RTbc)
    mflm, patchm = mm(mfl), (0.0 if _blank(patch) else float(patch) * f)
    ratem, ca0m, t650m = mm(repaired_rate), (0.0 if _blank(ca_orig) else float(ca_orig) * f), mm(t650)
    cam = 0.0 if _blank(ca_annular) else float(ca_annular) * f
    tshm, tminshm, t51m = mm(t_shell), mm(tmin_shell), mm(t51)
    Dm = None if _blank(D) else float(D) * g
    Hm = None if _blank(H) else float(H) * g
    life = 0.0 if _blank(coating_life) else float(coating_life)

    # ---- missing inputs ------------------------------------------------
    miss = []
    chk = [("age", age), ("Or", Or), ("t0", t0), ("RTip", RTip), ("RTbc", RTbc)]
    if zone_type != "Bottom plate":
        chk.append(("tmin_shell", tmin_shell))
        if edition == "2023":
            chk.append(("t650", t650))
    if zone_type == "Annular plate":
        if _blank(sg):
            miss.append("sg")
        elif float(sg) < 1.0:
            chk += [("D", D), ("H", H), ("t_shell", t_shell)]
        else:
            chk.append(("t51", t51))
    if repaired and _blank(repaired_rate):
        chk.append(("repaired_rate", repaired_rate))
    miss += [n for n, v in chk if _blank(v)]
    res = {"name": name, "zone_type": zone_type, "edition": edition}
    if miss:
        res.update(verdict="INPUT NEEDED", missing=" ".join(miss))
        return res
    age, Or = float(age), float(Or)
    if age <= 0 or Or <= 0:
        raise ValueError("age and Or must be > 0")

    # ---- rates (4.4.5.1) --------------------------------------------------
    coated = life >= Or
    stpr = 0.0 if coated else max(0.0, t0m - ripm) / age
    if cp:
        upr, upr_basis = 0.0, "effective CP, UPr = 0"
    elif repaired:
        upr, upr_basis = ratem, "repaired-area rate"
    else:
        if mfl_scanned and mflm is not None:
            basis = min(mflm, rbcm)
            upr_basis = "MFL Note 1: lesser of MFL threshold or min unrepaired"
        else:
            basis, upr_basis = rbcm, "minimum unrepaired thickness"
        upr = max(0.0, t0m - basis) / age
    base = min(ripm, rbcm) + (patchm if repaired else 0.0)
    rate = stpr + upr
    mrt = base - Or * rate

    # ---- limits -----------------------------------------------------------
    t44lim = T44_LIMIT_MM[t44]
    limits = [(t44lim, "Table 4.4")]
    notes = []
    czlim = None
    if zone_type in ("Critical zone", "Annular plate"):
        half_shell = 0.5 * tminshm
        # 4.4.5.4 prints 2.5 mm and 0.10 in. Use one unit system (1.1.3).
        cz_floor = (0.10 * IN) if units == "in" else CZ_FLOOR_MM
        if edition == "2018":
            czlim = max(cz_floor, min(0.5 * (t0m - ca0m), half_shell))
            lbl = "4.4.5.4 (2018: 1/2 original, 50% tmin shell, floor 2.5 mm or 0.10 in.)"
        else:
            czlim = max(cz_floor, min(0.5 * t650m, half_shell))
            lbl = "4.4.5.4 (2023: 1/2 API 650 thk, 50% tmin shell, floor 2.5 mm or 0.10 in.)"
        if zone_type == "Critical zone" and isolated_ok and edition == "2023":
            notes.append("Isolated pitting judged not to affect integrity: Table 4.4 used (4.4.5.4, 2023)")
        else:
            limits.append((czlim, lbl))
        notes.append("Critical zone: averaging of bottom thickness is not permitted; "
                     "isolated pitting evaluation is for the storage tank engineer (4.4.5.4)")
    annreq = None
    if zone_type == "Annular plate":
        if float(sg) < 1.0:
            stress = shell_stress_mpa(Dm, Hm, tshm)
            t45 = table45_mm(tshm, stress, interpolate)
            res["shell_stress_mpa"] = stress
            if t45 is None:
                res.update(verdict="NOT COVERED", note="Shell stress above Table 4.5 range; stress analysis needed (4.4.6.1)",
                           mrt_mm=mrt)
                return res
            annreq = t45 + cam
            limits.append((annreq, "4.4.6.2 Table 4.5 + CA"))
        else:
            annreq = t51m + cam
            limits.append((annreq, "4.4.6.3 API 650 Table 5.1 (input) + CA"))
        notes.append("Annular plate: seismic evaluation is not covered (4.4.6.4); foundation settlement is not covered (Table 4.5 note and Annex B).")
    lim, basis_txt = max(limits, key=lambda x: x[0])
    margin = mrt - lim
    life_max = None if rate <= 0 else max(0.0, (base - lim) / rate)

    # ---- interval (6.4.2) -------------------------------------------------
    cap = 30.0 if rpb else 20.0
    if Or > cap:
        interval = "EXCEEDS 6.4.2 maximum (%g y)" % cap
    elif interval_type.lower().startswith("init") and Or > 10:
        interval = "WARNING: initial interval above 10 y needs Table 6.1 credits (6.4.2.1.1)"
    else:
        interval = "Within %g y cap (6.4.2)" % cap

    res.update(
        verdict="PASS" if mrt >= lim else "FAIL",
        stpr_mm=stpr, upr_mm=upr, upr_basis=upr_basis, coated=coated,
        base_mm=base, base_in=base / IN, mrt_mm=mrt, mrt_in=mrt / IN,
        limit_mm=lim, limit_in=lim / IN, governing=basis_txt,
        margin_mm=margin, margin_in=margin / IN,
        life_max=life_max, interval=interval,
        table44_mm=t44lim, cz_limit_mm=czlim, annular_req_mm=annreq,
        notes=notes, missing="",
    )
    return res


def compute_zones(common, zones):
    """common: dict of global inputs; zones: list of per-zone dicts."""
    return [compute_zone(**{**common, **z}) for z in zones]


# ---------------------------------------------------------------------------
# Worked example (invented data, not a real tank)
# ---------------------------------------------------------------------------
EXAMPLE_COMMON = dict(
    units="mm", edition="2018", age=20, Or=10, table44="No detection/containment",
    cp=False, mfl_scanned=True, mfl=4.8, D=30, H=12, t_shell=16, tmin_shell=12,
    sg=0.85, ca_orig=0, t650=6.0, ca_annular=0, t51=None, interpolate=False,
    rpb=False, interval_type="Subsequent",
)
EXAMPLE_ZONES = [
    dict(name="1 General, unrepaired", zone_type="Bottom plate", t0=8.0, RTip=6.0, RTbc=4.0, coating_life=0),
    dict(name="2 Repaired (patch)", zone_type="Bottom plate", t0=8.0, RTip=8.0, RTbc=4.0, coating_life=15,
         repaired=True, patch=6.0, repaired_rate=0.20),
    dict(name="3 MFL threshold (Note 1)", zone_type="Bottom plate", t0=8.0, RTip=8.0, RTbc=5.2, coating_life=15),
    dict(name="4 Critical zone, 2018 text", zone_type="Critical zone", t0=8.0, RTip=8.0, RTbc=5.2, coating_life=15),
    dict(name="5 Annular plate", zone_type="Annular plate", t0=8.0, RTip=8.0, RTbc=5.2, coating_life=15),
]
EXAMPLE_EXPECTED = {  # mrt_mm, verdict
    "1 General, unrepaired": (1.0, "FAIL"),
    "2 Repaired (patch)": (8.0, "PASS"),
    "3 MFL threshold (Note 1)": (3.6, "PASS"),
    "4 Critical zone, 2018 text": (3.6, "FAIL"),
    "5 Annular plate": (3.6, "FAIL"),
}


def _fmt(r):
    if r["verdict"] in ("INPUT NEEDED",):
        return "%-28s INPUT NEEDED: %s" % (r["name"], r["missing"])
    if r["verdict"] == "NOT COVERED":
        return "%-28s NOT COVERED: %s" % (r["name"], r["note"])
    life = "no limit (zero rate)" if r["life_max"] is None else "%.1f y" % r["life_max"]
    return (
        "%-28s %-13s MRT %6.2f mm (%5.3f in.)  limit %5.2f mm (%5.3f in.)  margin %+6.2f mm  %s\n"
        "%-28s governing: %s | StPr %.3f UPr %.3f mm/y | Or_max %s | %s"
        % (r["name"], r["zone_type"], r["mrt_mm"], r["mrt_in"], r["limit_mm"], r["limit_in"],
           r["margin_mm"], r["verdict"], "", r["governing"], r["stpr_mm"], r["upr_mm"], life, r["interval"])
    )


CHECKLIST = (
    "Not calculated here: settlement (Annex B), critical-zone patch limits "
    "(9.11.1.1 / 9.11.1.2), leak detection verification, CP survey."
)


def build_parser():
    p = argparse.ArgumentParser(
        description="Tank bottom MRT per API 653 4.4.5.1. " + NOTICE,
        epilog="Thickness and rate inputs in --units (mm or in.). D and H in m or ft.")
    p.add_argument("--example", action="store_true", help="run the invented worked example")
    p.add_argument("--zones-json", help="JSON file: {\"common\": {...}, \"zones\": [{...}]}")
    p.add_argument("--json", action="store_true", help="print results as JSON")
    p.add_argument("--units", choices=("mm", "in"), default="mm")
    p.add_argument("--edition", choices=("2023", "2018"), default="2023",
                   help="wording used for 4.4.5.4 (2023 = Add. 3 text, also in Add. 4; 2018 = Add. 1 and 2 text)")
    p.add_argument("--age", type=float, help="tank bottom age, years")
    p.add_argument("--Or", type=float, help="interval to next internal inspection, years")
    p.add_argument("--table44", default="No detection/containment",
                   choices=sorted(T44_LABELS) + sorted(T44_LIMIT_MM))
    p.add_argument("--cp", action="store_true", help="effective cathodic protection (UPr = 0)")
    p.add_argument("--mfl-scanned", action="store_true", help="floor scanned by MFL (Note 1)")
    p.add_argument("--mfl", type=float, help="MFL threshold thickness")
    p.add_argument("--zone-type", choices=TYPES, default="Bottom plate")
    p.add_argument("--name", default="zone")
    p.add_argument("--t0", type=float, help="original (nominal) thickness")
    p.add_argument("--RTip", type=float, help="min remaining thickness, product side, after repairs")
    p.add_argument("--RTbc", type=float, help="min remaining thickness, soil side, after repairs")
    p.add_argument("--coating-life", type=float, default=0.0,
                   help="expected coating life, years (StPr = 0 if >= Or)")
    p.add_argument("--repaired", action="store_true")
    p.add_argument("--patch", type=float, default=0.0, help="patch plate thickness")
    p.add_argument("--repaired-rate", type=float, help="corrosion rate of repaired area, thickness/year")
    p.add_argument("--isolated-ok", action="store_true",
                   help="critical zone, 2023: engineer judged isolated pitting not to affect integrity")
    p.add_argument("--D", type=float, help="tank diameter (m or ft)")
    p.add_argument("--H", type=float, help="design liquid level (m or ft)")
    p.add_argument("--t-shell", type=float, help="first shell course thickness as constructed")
    p.add_argument("--tmin-shell", type=float, help="tmin of lower shell course per 4.3.3.1")
    p.add_argument("--sg", type=float, help="product specific gravity")
    p.add_argument("--ca-orig", type=float, default=0.0, help="original corrosion allowance (2018 wording)")
    p.add_argument("--t650", type=float, default=6.0, help="API 650 required bottom thickness excl. CA (2023 wording)")
    p.add_argument("--ca-annular", type=float, default=0.0, help="specified corrosion allowance added to annular requirement")
    p.add_argument("--t51", type=float, help="API 650 Table 5.1 annular thickness (SG >= 1.0), user input")
    p.add_argument("--interpolate", action="store_true", help="interpolate Table 4.5 on shell stress")
    p.add_argument("--rpb", action="store_true", help="tank has a release prevention barrier (30 y cap)")
    p.add_argument("--interval-type", choices=("Subsequent", "Initial"), default="Subsequent")
    return p


def main(argv=None):
    a = build_parser().parse_args(argv)
    print(NOTICE, file=sys.stderr)
    if a.example:
        results = compute_zones(EXAMPLE_COMMON, EXAMPLE_ZONES)
    elif a.zones_json:
        with open(a.zones_json, encoding="utf-8") as fh:
            d = json.load(fh)
        results = compute_zones(d.get("common", {}), d["zones"])
    else:
        kw = dict(
            units=a.units, edition=a.edition, age=a.age, Or=a.Or, table44=a.table44, cp=a.cp,
            mfl_scanned=a.mfl_scanned, mfl=a.mfl, zone_type=a.zone_type, name=a.name, t0=a.t0,
            RTip=a.RTip, RTbc=a.RTbc, coating_life=a.coating_life, repaired=a.repaired,
            patch=a.patch, repaired_rate=a.repaired_rate, isolated_ok=a.isolated_ok, D=a.D, H=a.H,
            t_shell=a.t_shell, tmin_shell=a.tmin_shell, sg=a.sg, ca_orig=a.ca_orig, t650=a.t650,
            ca_annular=a.ca_annular, t51=a.t51, interpolate=a.interpolate, rpb=a.rpb,
            interval_type=a.interval_type)
        results = [compute_zone(**kw)]
    if a.json:
        print(json.dumps(results, indent=2))
    else:
        for r in results:
            print(_fmt(r))
            for n in r.get("notes", []):
                print("   note: " + n)
        print()
        print(CHECKLIST)
        print(NOTICE)
    return 0


if __name__ == "__main__":
    sys.exit(main())
