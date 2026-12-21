from pathlib import Path

import openpyxl
from openpyxl.cell.cell import Cell
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

root = Path(__file__).resolve().parent
wb = openpyxl.load_workbook(root / 'Z-Purlin_Excel.xlsx')
ws = wb['Z-Purlin Design']


def _set_cell(
    sheet: Worksheet,
    coord: str,
    value: str | int | float | None,
    fill: PatternFill | None = None,
) -> None:
    cell = sheet[coord]
    if isinstance(cell, Cell):
        cell.value = value
        if fill is not None:
            setattr(cell, 'fill', fill)

# Define styles
grey_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
yellow_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
bold_font = Font(bold=True)
normal_font = Font(bold=False)

# 1. Section 4 Effective Width & Edge Stiffener (IS 801:1975 Cl. 5.2.1.1 & Cl. 5.2.2.1)
# NOTE: D52 (f) is in N/mm² (MPa). IS 801:1975 constants (1435, 2120, 465, 281200) are in kgf/cm²;
# convert via 1 N/mm² = 10.197162 kgf/cm² (verified against V. IS 801-Zee PDF p. 2: Fc=210 MPa -> 2141 kgf/cm² -> (w/t)_lim=31.0).
_set_cell(ws, 'D52', '=D17', grey_fill)

_set_cell(ws, 'D53', '=1435/SQRT(D52*10.197162)', grey_fill)
ws['G53'] = 'IS 801 Cl. 5.2.1.1(a): 1435/√f_kgf = 449.4/√f_MPa'

_set_cell(ws, 'D54', '=D35', grey_fill)  # Use already computed w_f/t

_set_cell(ws, 'D55', '=IF(D54<=D53, 1, (2120/SQRT(D52*10.197162))*(1/D54)*(1-465/(D54*SQRT(D52*10.197162))))', grey_fill)

_set_cell(ws, 'D56', '=D55*D31', grey_fill)

_set_cell(ws, 'D59', '=D36', grey_fill)

_set_cell(ws, 'D60', 14, grey_fill)

# Lip check per IS 801:1975 Cl. 5.2.2.1: Imin = max(9.2*t^4, 1.83*t^4*sqrt((w/t)^2 - 281200/f_kgf)) in mm^4
_set_cell(ws, 'D61', '=MAX(9.2*(D27^4), 1.83*(D27^4)*SQRT(MAX(0, (D31/D27)^2 - 281200/(D52*10.197162))))', grey_fill)
ws['G61'] = 'IS 801 Cl. 5.2.2.1: max(9.2·t⁴, 1.83·t⁴·√((w/t)²−281200/f_kgf))'

_set_cell(ws, 'D62', '=D27*(D32^3)/12', grey_fill)

_set_cell(ws, 'D65', '=MAX(0, D31-D56)', grey_fill)

_set_cell(ws, 'D66', '=D65*D27', grey_fill)

# 2. Fix Shear Area & IS 801:1975 Cl. 6.4.1 Allowable Shear Stress (Rows 136-139)
ws['D136'] = '=D30*D27'
ws['G136'] = 'Flat web width × thickness'
# IS 801 Cl. 6.4.1 (MPa): yield cap 0.40*fy; inelastic 399.3*sqrt(fy)/(h/t) for h/t <= 1437.4/sqrt(fy);
# elastic 573700/(h/t)^2 for h/t > 1437.4/sqrt(fy) (converted from 1275*sqrt(fy_kgf)/(h/t) & 5.85e6/(h/t)^2 kgf/cm²).
ws['D138'] = '=MIN(0.4*D12, IF((D30/D27)<=4590/SQRT(D12*10.197162), (1275*SQRT(D12*10.197162)/(D30/D27))/10.197162, (5850000/((D30/D27)^2))/10.197162))'
ws['G138'] = 'IS 801 Cl. 6.4.1: min(0.40·fy, inelastic 399.3·√fy/(h/t), elastic 573.7×10³/(h/t)²)'
ws['D139'] = '=IF(D138<0.4*D12-1E-6,"YES (buckling governs)","NO (yield governs)")'

# 3. Fix LTB (IS 801 Cl 6.3)
ws['B149'] = 'Bending coefficient Cb'
_set_cell(ws, 'D149', 1.0, yellow_fill)  # Align with STAAD

ws['B151'] = 'LTB parameter P = L²·Zxx / (D·Iyc)'
ws['C151'] = 'P'
ws['D151'] = '=(D148^2 * D42) / (D24 * D150)'
ws['E151'] = '—'
ws['G151'] = 'IS 801 Cl. 6.3(b)'

ws['B152'] = 'Limit 1 (0.18·π²·E·Cb / fy)'
ws['C152'] = 'Lim1'
ws['D152'] = '=0.18*PI()^2*D14*D149/D12'
ws['E152'] = '—'
ws['G152'] = 'Lower bound for LTB'

ws['B153'] = 'Limit 2 (0.90·π²·E·Cb / fy)'
ws['C153'] = 'Lim2'
ws['D153'] = '=0.90*PI()^2*D14*D149/D12'
ws['E153'] = '—'
ws['G153'] = 'Upper bound for LTB'

ws['B154'] = 'Allowable LTB stress Fb_LT (IS 801 Cl 6.3)'
ws['C154'] = 'Fb,LT'
ws['D154'] = '=IF(D151<D152, 0.6*D12, IF(D151<D153, (2/3)*D12 - (D12^2 * D151)/(2.7 * PI()^2 * D14 * D149), 0.3 * PI()^2 * D14 * D149 / D151))'
ws['E154'] = 'N/mm²'
ws['G154'] = 'IS 801 Cl 6.3(b) methodology'

ws['B155'] = 'LTB utilisation (fb / Fb,LT)'
ws['C155'] = 'UR_LT'
ws['D155'] = '=D131/D154'
ws['E155'] = '—'
ws['F155'] = '=IF(D131<=D154, "PASS", "FAIL")'
ws['G155'] = 'Must ≤ 1.00'

# Need to update UR_max formula to reflect these row changes if necessary
# UR_max formula in D199: =MAX(D133,D140,D145,D155,D159,D167,D174,D248,D256,D267)
ws['D199'] = '=MAX(D133,D140,D145,D155,D159,D167,D174,D248,D256,D267)'

# 4. Fix Combined Bending + Shear (Web) - IS 801 Cl. 6.4.3
ws['B170'] = 'fbw / Fbw (Web bending)'
ws['C170'] = 'R1'
ws['D170'] = '=(D131*(1-D27/(0.5*D24))) / MIN(3585000/(D34^2), D132)'
ws['E170'] = '—'
ws['G170'] = 'fbw uses extreme fibre adjusted to web; Fbw capped at Fb'

# 5. Fix ArrayFormula references to direct references
ws['D96'] = '=D90'
ws['D98'] = '=D94'
ws['D99'] = '=D95'
ws['D130'] = '=D68'
ws['D132'] = '=D17'
ws['D148'] = '=D79'
ws['D150'] = '=D46'
ws['D157'] = '=D123'
ws['D158'] = '=D124'
ws['D162'] = '=D131'
ws['D164'] = '=D132'
ws['D165'] = '=D17'
ws['D167'] = '=D166'
ws['D174'] = '=D172'

ws['D212'] = '=D275'
ws['D251'] = '=D212'
ws['C260'] = '=D111'
ws['D260'] = '=D235'
ws['C261'] = '=D123'
ws['D261'] = '=D246'
ws['D263'] = '=D234'
ws['D264'] = '=D225'
ws['D266'] = '=D17'
ws['D277'] = '=D272'
ws['D289'] = '=D99'
ws['D291'] = '=D99'
ws['D293'] = '=D99'
ws['D294'] = '=D99'
ws['D178'] = '=D22'
ws['D179'] = '=D38'
ws['D180'] = '=D111'
ws['D181'] = '=D112'
ws['D182'] = '=D117'
ws['D183'] = '=D131'
ws['D184'] = '=D137'
ws['D185'] = '=D123'
ws['D186'] = '=D124'

# Update Summary Table references
ws['E190'] = '=D133'
ws['F190'] = '=F133'
ws['E191'] = '=D140'
ws['F191'] = '=F140'
ws['E192'] = '=D145'
ws['F192'] = '=F145'
ws['E193'] = '=D155'
ws['F193'] = '=F155'
ws['E194'] = '=D159'
ws['F194'] = '=F159'
ws['E195'] = '=D167'
ws['F195'] = '=F167'
ws['E196'] = '=D174'
ws['F196'] = '=F174'

# Uplift LTB also needs to be updated with IS 801 formula
ws['B252'] = 'LTB parameter P,up = Ly²·Zxx / (D·Iyc)'
ws['C252'] = 'P,up'
ws['D252'] = '=(D251^2 * D42) / (D24 * D150 * D277)'  # Applying torsional restraint k_ast
ws['E252'] = '—'

ws['B253'] = 'Limit 1 (0.18·π²·E·Cb / fy)'
ws['C253'] = 'Lim1'
ws['D253'] = '=0.18*PI()^2*D14*D149/D12'
ws['E253'] = '—'

ws['B254'] = 'Limit 2 (0.90·π²·E·Cb / fy)'
ws['C254'] = 'Lim2'
ws['D254'] = '=0.90*PI()^2*D14*D149/D12'
ws['E254'] = '—'

ws['B255'] = 'Allowable Fb,LT,up (IS 801 Cl 6.3)'
ws['C255'] = 'Fb,LT,up'
ws['D255'] = '=IF(D252<D253, 0.6*D12, IF(D252<D254, (2/3)*D12 - (D12^2 * D252)/(2.7 * PI()^2 * D14 * D149), 0.3 * PI()^2 * D14 * D149 / D252))'
ws['E255'] = 'N/mm²'

ws['B256'] = 'Uplift LTB utilisation (fb,up / Fb,LT,up)'
ws['C256'] = 'UR_LT,up'
ws['D256'] = '=(MAX(ABS(D231),ABS(D232))*1000000/D68)/D255'
ws['E256'] = '—'

# Now we need to update references to D256 -> D256 (no change needed for D256)
ws['D199'] = '=MAX(D133,D140,D145,D155,D159,D167,D174,D248,D256,D267)'
ws['D279'] = '=IF(D256<=1,"✓ Bracing adequate — Uplift LTB PASSES","✗ Add more anti-sag ties or upgrade section")'
ws['F279'] = '=IF(D256<=1,"PASS","FAIL")'
ws['A303'] = '="FINAL VERDICT:  "&IF(D199<=1,"✓ DESIGN SATISFACTORY (continuous behavior) — Section "&D22&" is adequate. Governing check: "&D200&" (UR_max = "&TEXT(D199,"0.000")&"). Spare capacity = "&TEXT(1-D199,"0.0%")&". Simple-span UR = "&TEXT(MAX(D133,D140,D145,D155,D159,D167,D174),"0.000")&"; Continuous URs — Uplift LTB = "&TEXT(D256,"0.000")&", Neg-M at Lap = "&TEXT(D267,"0.000")&", Cont. Deflection = "&TEXT(D248,"0.000")&".","✗ DESIGN NOT ADEQUATE — Section "&D22&" FAILS under continuous behavior. Governing check: "&D200&" (UR_max = "&TEXT(D199,"0.000")&"). Simple-span UR = "&TEXT(MAX(D133,D140,D145,D155,D159,D167,D174),"0.000")&"; Uplift LTB = "&TEXT(D256,"0.000")&", Neg-M at Lap = "&TEXT(D267,"0.000")&", Cont. Deflection = "&TEXT(D248,"0.000")&". Add anti-sag ties / eave strut, increase section, or reduce span.")'

# Update D200 string references
ws['D200'] = '=IF(D199=D133,"Bending (Cl 6.1)",IF(D199=D140,"Shear (Cl 6.4.1)",IF(D199=D145,"Web Crippling (Cl 6.7)",IF(D199=D155,"LTB simple (Cl 6.3)",IF(D199=D159,"Deflection (L/180)",IF(D199=D167,"Biaxial Bending",IF(D199=D174,"Combined B+S (Cl 6.4.3)",IF(D199=D248,"Deflection continuous (L/180)",IF(D199=D256,"Uplift LTB (Cl 13.7)",IF(D199=D267,"Neg Moment at Lap (Cl 13.7b)","—"))))))))))'

# 6. Apply Conditional Formatting properly (just visually in the cells for now via formula)
# Openpyxl doesn't fully execute formulas, so we just set the formulas.
# Let's ensure formatting is applied.
green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
green_font = Font(color='006100')
red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
red_font = Font(color='9C0006')


# Function to add conditional formatting
def add_pass_fail_cf(sheet, cell_range):
    sheet.conditional_formatting.add(
        cell_range,
        CellIsRule(operator='equal', formula=['"PASS"'], stopIfTrue=True, fill=green_fill, font=green_font),
    )
    sheet.conditional_formatting.add(
        cell_range,
        CellIsRule(operator='equal', formula=['"FAIL"'], stopIfTrue=True, fill=red_fill, font=red_font),
    )


pass_fail_cells = [
    'F34', 'F35', 'F36', 'F57', 'F63', 'F125', 'F133', 'F140', 'F145', 'F155',
    'F159', 'F167', 'F174', 'F190', 'F191', 'F192', 'F193', 'F194', 'F195',
    'F196', 'F199', 'F267', 'F279',
]
for cell in pass_fail_cells:
    add_pass_fail_cf(ws, cell)

# 7. Add Data Validation

# Section designation
dv_section = DataValidation(type="list", formula1="=$A$318:$A$484", allow_blank=False)
ws.add_data_validation(dv_section)
dv_section.add(ws['D22'])

# Sag rod Yes/No
dv_yn = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
ws.add_data_validation(dv_yn)
dv_yn.add(ws['D76'])
dv_yn.add(ws['D271'])

# Continuity
dv_cont = DataValidation(type="list", formula1='"Simple Span,2-Span Continuous,3-Span Continuous,4-Span Continuous"', allow_blank=False)
ws.add_data_validation(dv_cont)
dv_cont.add(ws['D204'])

# 8. Clean up unused/orphan cells
for r in [200, 201, 302, 303, 304, 310]:
    orphan_cell = ws.cell(row=r, column=8)  # Column H
    if isinstance(orphan_cell, Cell):
        orphan_cell.value = None

output = root / 'generated' / 'Z-Purlin_Excel_Corrected.xlsx'
output.parent.mkdir(exist_ok=True)
with output.open('xb') as stream:
    wb.save(stream)
print(f"Saved review copy: {output}")
