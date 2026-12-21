# `purlin` — Permanent Engineering & Development Standards

Read [`PROJECT_CONTEXT.md`](docs/engineering/PROJECT_CONTEXT.md), [`ENGINEERING_DECISIONS.md`](docs/engineering/ENGINEERING_DECISIONS.md), [`VALIDATION.md`](docs/engineering/VALIDATION.md), [`VERIFICATION_MATRIX.md`](docs/engineering/VERIFICATION_MATRIX.md), and [`ROADMAP.md`](docs/engineering/ROADMAP.md) before editing.

## 1. Repository Role & File Ownership
- **Role:** Cold-formed Z-purlin (IS 801:1975) and composite steel deck slab (IS 456:2000 / EN 1994-1-1) engineering spreadsheets paired with Python formula-auditing and safe workbook-generation scripts.
- **Tracked Reference Workbooks (READ-ONLY — NEVER OVERWRITE):**
  - `Z-Purlin_Excel.xlsx`, `Z-Purlin_Excel_Corrected.xlsx`
  - `Composite_steel_deck_slab_design.xlsx` (contains independently verified P0 defects in Rows 90 & 141–143; keep untouched until explicit engineer sign-off)
  - `V. IS 801-Zee with lips having axial compression and bending.pdf` (STAAD.Pro benchmark reference)
- **Python Scripts & Generators:**
  - `update_excel.py` → generates corrected Z-purlin workbook ONLY under gitignored `generated/`.
  - `composite_deck_audit.py` & `update_composite_deck.py` → audits tracked deck workbook read-only and writes corrected review copy ONLY under gitignored `generated/Composite_steel_deck_slab_design_Corrected.xlsx`.

## 2. Governing Standards, Units & Critical Invariants
- **IS 801:1975 (Z-Purlin):** Published constants (`1435`, `2120`, `465`, `281200`, `1275`, `5850000`) are in **kgf/cm²** (`1 MPa = 10.197162 kgf/cm²`). NEVER feed `MPa` stresses directly into `kgf/cm²` clause formulas!
- **Composite Steel Deck Slab:**
  - Construction bending capacity `M_Rd,p = W_e * f_yp,d / 1e6` (`kN·m/m` — NEVER multiply by `*1000`).
  - Vertical concrete shear width per metre is concrete rib trough width `b_w,s = b_o * 1000 / b_r` (NOT `1000 mm/m`), with IS 456 Table 19 `tau_c` or EN 1992-1-1 Cl. 6.2.2 `V_Rd,c`.
  - Do not mix IS 456 `0.36*f_ck` neutral-axis depth `x_u` with rectangular centroid `d_p - x_u/2` (use `d_p - 0.42*x_u` for IS 456, or `0.85*f_cd` with `x_pl/2` for EN 1994-1-1).

## 3. Mandatory Offline Verification
```powershell
python -m unittest test_is801_formulas.py test_composite_deck_audit.py -v
python composite_deck_audit.py
```
- **Environment Boundary:** `openpyxl` verifies formula text and Python reference equations ONLY — it does NOT execute Microsoft Excel's calculation engine. Native Excel recalculation and cached-value verification require local Microsoft Excel on Windows and must be reported separately.

## 4. Safety & Git Rules
- Never overwrite tracked `.xlsx` files or commit `generated/`, `__pycache__/`, or `.txt` dumps.
- Default branch: `codex/engineering-baseline`. Work on feature branches; update `VALIDATION.md` & `VERIFICATION_MATRIX.md` with exact hand-calculated benchmarks before any formula change.
