# Validation | 2026-12-13

With openpyxl and PyMuPDF run `python extract_excel.py`, `python extract_pdf.py`, `python update_excel.py`. Extracted seven PDF pages. A repeat update raised FileExistsError as intended; no tracked workbook changed. Original Z: 234 formulas. Tracked and generated corrected: 244 each. Deck: 286. No literal #REF! in scanned formulas.

## Limits

33 corrected formula texts differ between the generated and tracked files, including D131 (IFERROR prefix), D138 (decimal notation) and C293. String differences do not prove numerical differences. No Excel-native recalculation, code edition check or independently verified IS 801 example in this pass.

## IS 801:1975 Unit & Formula Audit (2026-12-20)

Verified `update_excel.py` formulas against the official STAAD.Pro benchmark included in this repo (`V. IS 801-Zee with lips having axial compression and bending.pdf`, pp. 2–4; $1\text{ MPa} = 10.197162\text{ kgf/cm}^2$):
- **Cl. 5.2.1.1(a) effective width (`D53`, `D55`):** Previously passed MPa (`D52`) directly into kgf/cm² constants (`1435`, `2120`, `465`), inflating $(w/t)_{\lim}$ by $\sqrt{10.197162}=3.193\times$ (e.g., `117.2` instead of `36.7` at $f=150\text{ MPa}$), bypassing local-buckling reduction for all flanges $w/t \le 60$. Fixed via `D52*10.197162`; matches PDF p. 2 benchmark ($F_c=210\text{ MPa} \Rightarrow (w/t)_{\lim}=31.01$, $h_{\text{eff}}=90.15\text{ mm}$).
- **Cl. 5.2.2.1 lip minimum inertia (`D61`):** Fixed broken dimensional expression `(w/t)^2*f - 28400` divided by `(t+4.7*w_l)` to `MAX(9.2*t^4, 1.83*t^4*SQRT(MAX(0, (w/t)^2 - 281200/(f*10.197162))))` in $\text{mm}^4$.
- **Cl. 6.4.1 web shear (`D138`):** Replaced unconservative `1275000/(h/t)^2` (2.22× too high for slender webs) with the three-branch IS 801:1975 formula (`0.40*fy`, inelastic `1275*sqrt(fy_kgf)/(h/t)`, elastic `5850000/(h/t)^2` converted to MPa).
- **Conditional formatting (`F155`):** Fixed typo `F156` → `F155` (`UR_LT` status cell).
- Tracked reference workbooks remain untouched per `AGENTS.md`; `python update_excel.py` (generating `generated/Z-Purlin_Excel_Corrected.xlsx`) and `python -m unittest test_is801_formulas.py -v` (5/5 tests) pass.

## Composite Steel Deck Slab Audit (`Composite_steel_deck_slab_design.xlsx`, 2026-12-21)

Added read-only verification module `composite_deck_audit.py`, unit suite `test_composite_deck_audit.py`, and GitHub Actions CI (`.github/workflows/ci.yml`). Tracked workbooks remain untouched per `AGENTS.md`. Four critical defects and one moderate code-mixing defect were independently verified in `Composite_steel_deck_slab_design.xlsx`:
- **Row 90 (`M_Rd,p`, CRITICAL — 1000× unconservative):** Formula `=D79*D89/1000000*1000` multiplies an already-converted `kN·m/m` value by an extraneous `*1000`, giving `6522.73 kN·m/m` instead of `6.523 kN·m/m`. Against construction demand `M_Ed,c = 7.013 kN·m/m`, the true utilization is **`1.075` (`FAIL`)**, whereas the workbook falsely reports `0.001` (`PASS`).
- **Row 141 (`b_w,s`, CRITICAL — 2.0× unconservative):** Formula `=(D15-D16)*1000/D15+D16*1000/D15` simplifies identically to `1000 mm/m` instead of concrete rib trough width `b_o * 1000 / b_r = 500 mm/m`.
- **Row 142 (`τ_c`, CRITICAL — 2.39× unconservative):** Formula `=0.62*SQRT(D32)/D42` evaluates to `2.264 MPa` for M30 concrete, exceeding IS 456:2000 Table 19 (`0.947 MPa` at rib `pt = 2.86%`, and even higher above typical slab reinforcement ratios `0.50–0.66 MPa`).
- **Row 143 (`V_c,Rd`, CRITICAL — 4.78×–5.19× unconservative):** Hardcodes `1000 mm` width instead of `D141` and uses inflated `D142`, yielding `237.71 kN/m` vs independent EN 1992-1-1 Cl. 6.2.2 `V_Rd,c = 45.79 kN/m` (IS 456 Table 19 `49.72 kN/m`) against demand `V_Ed,s = 26.65 kN/m`.
- **Rows 126 & 128 (`x_pl` / `z_pl`, MODERATE):** Mixes IS 456 parabolic-rectangular `0.36*fck` neutral-axis depth (`x_u = 44.19 mm`) under an EN 1994-1-1 Cl. 9.7.2 heading with rectangular centroid `d_p - x/2` instead of `d_p - 0.42*x_u` (IS 456) or `0.85*f_cd` (EN 1994-1-1).
- Added safe review-copy generator `update_composite_deck.py` (writes corrected formulas for Rows 90, 128, 141–143 ONLY to gitignored `generated/Composite_steel_deck_slab_design_Corrected.xlsx`, refusing to overwrite tracked `.xlsx` files).

All 9/9 unit tests (`test_is801_formulas.py` + `test_composite_deck_audit.py`) pass (`0.832s`). Native Microsoft Excel recalculation remains pending local Excel execution.
