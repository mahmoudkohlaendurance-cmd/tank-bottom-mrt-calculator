# Tank Bottom MRT Calculator

> Educational tool. Does not replace a qualified API 653 inspector or the code. Verify every result against the current edition.

Calculates the minimum remaining thickness (MRT) of a storage tank bottom at the end of the next inspection interval, per API 653 4.4.5.1, and compares it with the applicable limits.

Files
- `Tank_Bottom_MRT_Calculator.xlsx` : workbook, live formulas, mm and in.
- `tank_bottom_mrt.py` : single file, standard library only. CLI and importable `compute_zone()`.
- `test_tank_bottom_mrt.py` : unit tests (same cases as the workbook Tests sheet).
- `build_workbook.py` : regenerates the workbook (needs openpyxl; not needed to use the calculator).

## What it does

MRT = min(RTbc, RTip) - Or x (StPr + UPr)

- StPr = 0 for coated areas when the expected coating life is at least Or, else (t0 - RTip) / age.
- UPr = 0 with effective cathodic protection. Otherwise (t0 - thickness) / age, where for MFL-scanned floors (Note 1) the thickness is the lesser of the MFL threshold and the minimum unrepaired thickness.
- Repaired area: UPr is the entered repaired-area rate, and the patch thickness is added to min(RTbc, RTip).
- Limits (the largest applicable one governs):
  - Table 4.4: 2.54 mm (0.10 in.) with no leak detection and containment; 1.27 mm (0.05 in.) with it, or with a reinforced lining over 1.27 mm per API 652.
  - 4.4.5.4 critical zone (within 75 mm / 3 in. of the inside shell edge): see "Edition difference" below. Averaging is not permitted.
  - 4.4.6 annular plate: Table 4.5 (SG < 1.0) plus corrosion allowance, interpolation optional on shell stress 2.34 D (H - 1) / t. For SG >= 1.0 the API 650 Table 5.1 value is an input cell (not tabulated here).
- Per zone output: PASS / FAIL, governing limit and basis, margin, remaining life Or_max = (min(RTbc,RTip) + patch - limit) / (StPr + UPr), and a 6.4.2 interval check (20 y cap, 30 y with a release prevention barrier; initial interval above 10 y flagged for Table 6.1 credits).

Verdicts: PASS, FAIL, INPUT NEEDED (a required input is blank), NOT COVERED (shell stress above the Table 4.5 range, stress analysis needed).

## Edition difference (4.4.5.4)

The two texts read differently and both are offered (selector `4.4.5.4 wording`):
- Ed. 2014 Add. 4 (2018): smaller of one-half the original bottom thickness (excluding original corrosion allowance) or 50 % of tmin of the lower shell course, not less than 0.1 in.
- Ed. 2014 Add. 2023: smaller of 3 mm (0.118 in., one-half the API 650 required bottom thickness excluding CA) or 50 % of tmin of the lower shell course, not less than 2.5 mm. The 2023 text also leaves it to the storage tank engineer to decide whether isolated pitting or isolated corroded areas affect the critical zone; if not, Table 4.4 or RBI may determine the minimum. The flag `Isolated pitting OK` applies this (2023 wording, critical zone rows only).

The critical zone and annular rows are shown with a note: stress analysis or engineering evaluation (4.3.3.6) is outside this tool.

## Excel use

1. Open the sheet `Calculator`. Yellow cells are inputs; data validation restricts lists and numbers.
2. Select units (mm or in.). Thickness and rate inputs follow the selection; D and H are m or ft. Results show both mm and in.
3. Fill the global inputs, then up to 8 zones (zone type: Bottom plate, Critical zone, Annular plate). Blank zone name skips the row.
4. `Calc` holds the formulas (sheet protected without password, only to avoid accidental edits). `Tests` re-computes 11 cases and shows "Tests passed". `Table 4.5` holds the annular table (SI, with the USC table and a cross-check).

The workbook opens with the invented example loaded. Overwrite it.

## Python use

```
python tank_bottom_mrt.py --example
python tank_bottom_mrt.py --units mm --age 20 --Or 10 --t0 8 --RTip 6 --RTbc 4 --cp
python tank_bottom_mrt.py --zones-json zones.json --json
python test_tank_bottom_mrt.py
```

```python
import tank_bottom_mrt as m
r = m.compute_zone(units="mm", edition="2018", age=20, Or=10, t0=8, RTip=6, RTbc=4,
                   mfl_scanned=True, mfl=4.8)
print(r["mrt_mm"], r["verdict"])        # 1.0 FAIL
```

## Worked example (invented data, not a real tank)

20-year-old tank, 8.0 mm plate, no CP, no leak detection and containment (limit 2.54 mm), Or = 10 y, MFL threshold 4.8 mm.

| Case | Calculation | MRT | Limit | Result |
|---|---|---|---|---|
| 1 Unrepaired | product loss 2.0 (RTip 6.0, StPr 0.10); soil loss 4.0 (RTbc 4.0, UPr 0.20): 4.0 - 10 x 0.30 | 1.0 mm | 2.54 | FAIL |
| 2 Repaired | patch 6.0 on RTbc 4.0, rate 0.20, coated (StPr 0): (4.0 + 6.0) - 10 x 0.20 | 8.0 mm | 2.54 | PASS |
| 3 MFL Note 1 | worst unrepaired 5.2, MFL 4.8: UPr = (8.0 - 4.8)/20 = 0.16; 5.2 - 1.6 | 3.6 mm | 2.54 | PASS |
| 4 Critical zone (2018 wording) | original 8 mm: limit 4.0 | 3.6 mm | 4.0 | FAIL |
| 5 Annular plate | Table 4.5, shell 16 mm, low stress: 4.32 mm (0.17 in.) | 3.6 mm | 4.32 | FAIL |

With the 2023 wording the same case 4 limit is 3.0 mm and the result is PASS (test T6). This shows why the edition must be checked.

## Assumptions and limits

- Linear corrosion rate from age; no statistical (probabilistic, 4.4.5.2) method; no RBI.
- Zones are evaluated one at a time with the entered worst values after repairs; the tool does not read inspection data files.
- Table 4.5 values are read from the SI table (cross-checked against the USC table, within rounding). Step selection is the default; interpolation is optional. Shell stress is computed per the table note b (USC formula converted).
- API 650 Table 5.1 (SG >= 1.0) is not reproduced: enter the value for the actual shell stress.
- Where text differs between editions, both are provided (4.4.5.4). Other clauses are used as read from the 2023 addendum; 4.4.5.1 and Table 4.4 are the same in both editions checked.
- Interval check covers only the maximum caps stated in 6.4.2 and a flag for the initial interval; RBI intervals and Table 6.1 credits are not calculated.
- Not calculated here: settlement (Annex B), patch restrictions (9.10.1.1), leak detection verification, CP survey.

## Verification performed

Workbook recalculated in Microsoft Excel (full recalc): all 11 Tests rows OK, Calculator example results equal the Python results. Python unit tests: 8 tests OK.
