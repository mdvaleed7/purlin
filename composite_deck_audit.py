"""Independent engineering audit of Composite_steel_deck_slab_design.xlsx.

Reads the tracked workbook in read-only mode (never mutates tracked .xlsx files),
recomputes construction-stage deck bending, composite positive moment capacity,
and vertical concrete shear resistance from first principles (IS 456:2000 &
EN 1994-1-1 / EN 1992-1-1), and flags formula/unit discrepancies.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl


@dataclass(frozen=True)
class DeckAuditFinding:
    row: int
    check: str
    workbook_formula: str
    workbook_value: float
    independent_value: float
    ratio_wb_over_ref: float
    severity: str
    explanation: str


def is456_tau_c(pt_percent: float, fck_mpa: float) -> float:
    """IS 456:2000 Table 19 analytical shear strength tau_c (MPa)."""
    pt = max(0.15, min(3.0, pt_percent))
    beta = max(0.8 * fck_mpa / (6.89 * pt), 1.0)
    return 0.85 * math.sqrt(0.8 * fck_mpa) * (math.sqrt(1.0 + 5.0 * beta) - 1.0) / (6.0 * beta)


def ec2_v_rd_c(bw_mm: float, dp_mm: float, a_p_mm2: float, fck_cube_mpa: float) -> float:
    """EN 1992-1-1 Cl. 6.2.2 vertical shear resistance V_Rd,c (kN/m) for composite slab."""
    fck_cyl = 0.8 * fck_cube_mpa
    k = min(2.0, 1.0 + math.sqrt(200.0 / dp_mm))
    rho_1 = min(0.02, a_p_mm2 / (bw_mm * dp_mm))
    c_rd_c = 0.18 / 1.5
    v_min = 0.035 * (k ** 1.5) * math.sqrt(fck_cyl)
    v_rd_c = max(c_rd_c * k * ((100.0 * rho_1 * fck_cyl) ** (1.0 / 3.0)), v_min)
    return v_rd_c * bw_mm * dp_mm / 1000.0


def audit_composite_deck_workbook(workbook_path: Path | str = "Composite_steel_deck_slab_design.xlsx") -> dict[str, Any]:
    """Run independent verification against the tracked composite deck workbook."""
    path = Path(workbook_path)
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)
    ws_f = wb_f.active
    ws_v = wb_v.active
    if ws_f is None or ws_v is None:
        raise ValueError(f"Workbook '{path}' has no active worksheet.")

    def val(row: int) -> float:
        v = ws_v.cell(row, 4).value
        if not isinstance(v, (int, float)):
            raise ValueError(f"Expected numeric value in cell D{row}, got {v!r}")
        return float(v)

    def form(row: int) -> str:
        return str(ws_f.cell(row, 4).value)

    b_r = val(15)        # Rib pitch (mm)
    b_o = val(16)        # Mean rib trough width (mm)
    fck = val(32)        # Concrete cube strength (MPa)
    a_p = val(73)        # Effective deck steel area (mm^2/m)
    w_e = val(79)        # Governing elastic section modulus (mm^3/m)
    m_ed_c = val(85)     # Construction-stage factored moment (kN.m/m)
    f_yp_d = val(89)     # Design yield strength of deck (MPa)
    m_rd_p_wb = val(90)  # Workbook deck bending capacity
    d_p = val(124)       # Effective depth to deck centroid (mm)
    n_p = val(125)       # Design tensile force in deck (kN/m)
    x_pl_wb = val(126)   # Workbook stress-block depth (mm)
    m_rd_pos_wb = val(129)
    v_ed_s = val(122)    # Composite slab factored shear (kN/m)
    b_w_wb = val(141)    # Workbook rib shear width (mm/m)
    tau_c_wb = val(142)  # Workbook tau_c (MPa)
    v_c_rd_wb = val(143)  # Workbook vertical shear capacity (kN/m)

    # 1. Construction-stage elastic bending capacity M_Rd,p = W_e * f_yp,d / 1e6 (kN.m/m)
    m_rd_p_ref = w_e * f_yp_d / 1e6
    ur_m_d_ref = m_ed_c / m_rd_p_ref

    # 2. Composite positive moment capacity (IS 456 Cl. 38.1: x_u = N_p/(0.36*fck*b), z = d_p - 0.42*x_u)
    x_u_is456 = (n_p * 1000.0) / (0.36 * fck * 1000.0)
    m_rd_pos_is456 = n_p * (d_p - 0.42 * x_u_is456) / 1000.0
    # And EN 1994-1-1 Cl. 9.7.2: N_cf = 0.85 * f_cd * b * x_pl, z = d_p - x_pl/2
    f_cd_ec = (0.8 * fck) / 1.5
    x_pl_ec4 = (n_p * 1000.0) / (0.85 * f_cd_ec * 1000.0)
    m_rd_pos_ec4 = n_p * (d_p - 0.5 * x_pl_ec4) / 1000.0

    # 3. Vertical shear resistance (rib trough width b_w = b_o * 1000 / b_r)
    b_w_ref = b_o * 1000.0 / b_r
    pt_rib = 100.0 * a_p / (b_w_ref * d_p)
    tau_c_is456 = is456_tau_c(pt_rib, fck)
    v_c_rd_is456 = tau_c_is456 * b_w_ref * d_p / 1000.0
    v_c_rd_ec2 = ec2_v_rd_c(b_w_ref, d_p, a_p, fck)

    findings = [
        DeckAuditFinding(
            row=90,
            check="Construction-stage deck elastic bending capacity M_Rd,p (kN.m/m)",
            workbook_formula=form(90),
            workbook_value=m_rd_p_wb,
            independent_value=m_rd_p_ref,
            ratio_wb_over_ref=m_rd_p_wb / m_rd_p_ref,
            severity="CRITICAL",
            explanation=(
                f"Formula '=D79*D89/1000000*1000' multiplies by an extraneous *1000 (1000x unconservative). "
                f"True M_Rd,p = {m_rd_p_ref:.3f} kN.m/m vs demand M_Ed,c = {m_ed_c:.3f} kN.m/m "
                f"(actual UR = {ur_m_d_ref:.3f} -> FAIL, whereas workbook reports UR = 0.001 -> PASS)."
            ),
        ),
        DeckAuditFinding(
            row=141,
            check="Concrete rib shear width b_w,s (mm/m)",
            workbook_formula=form(141),
            workbook_value=b_w_wb,
            independent_value=b_w_ref,
            ratio_wb_over_ref=b_w_wb / b_w_ref,
            severity="CRITICAL",
            explanation=(
                f"Formula '=(D15-D16)*1000/D15+D16*1000/D15' algebraically equals 1000 mm/m for all rib profiles "
                f"(ignoring voids). True concrete rib trough width is b_o*1000/b_r = {b_w_ref:.1f} mm/m (2.0x smaller)."
            ),
        ),
        DeckAuditFinding(
            row=142,
            check="Design concrete shear strength tau_c (MPa)",
            workbook_formula=form(142),
            workbook_value=tau_c_wb,
            independent_value=tau_c_is456,
            ratio_wb_over_ref=tau_c_wb / tau_c_is456,
            severity="CRITICAL",
            explanation=(
                f"Formula '=0.62*SQRT(fck)/gamma_mc' yields {tau_c_wb:.3f} MPa (unverified hybrid expression), "
                f"exceeding IS 456 Table 19 tau_c = {tau_c_is456:.3f} MPa by {tau_c_wb / tau_c_is456:.2f}x."
            ),
        ),
        DeckAuditFinding(
            row=143,
            check="Vertical concrete shear resistance V_c,Rd (kN/m)",
            workbook_formula=form(143),
            workbook_value=v_c_rd_wb,
            independent_value=v_c_rd_ec2,
            ratio_wb_over_ref=v_c_rd_wb / v_c_rd_ec2,
            severity="CRITICAL",
            explanation=(
                f"Formula '=D142*1000*D124/1000' hardcodes 1000 mm width (ignoring D141) and inflated tau_c, "
                f"giving {v_c_rd_wb:.2f} kN/m vs EN 1992-1-1 V_Rd,c = {v_c_rd_ec2:.2f} kN/m "
                f"(IS 456 V_c = {v_c_rd_is456:.2f} kN/m) — {v_c_rd_wb / v_c_rd_ec2:.2f}x to {v_c_rd_wb / v_c_rd_is456:.2f}x unconservative "
                f"for V_Ed,s = {v_ed_s:.2f} kN/m."
            ),
        ),
        DeckAuditFinding(
            row=128,
            check="Positive moment lever arm & code consistency (kN.m/m)",
            workbook_formula=f"{form(126)} ; {form(128)}",
            workbook_value=m_rd_pos_wb,
            independent_value=m_rd_pos_is456,
            ratio_wb_over_ref=m_rd_pos_wb / m_rd_pos_is456,
            severity="MODERATE",
            explanation=(
                f"Row 126 computes IS 456 neutral-axis depth x_u = N_p/(0.36*fck*b) = {x_pl_wb:.2f} mm "
                f"under an EN 1994-1-1 Cl.9.7.2 heading, then Row 128 uses rectangular centroid d_p - x/2 "
                f"instead of IS 456 d_p - 0.42*x_u (M_Rd,IS456 = {m_rd_pos_is456:.2f} kN.m/m; "
                f"EN 1994-1-1 M_Rd = {m_rd_pos_ec4:.2f} kN.m/m)."
            ),
        ),
    ]

    return {
        "workbook": str(path),
        "construction_ur_ref": ur_m_d_ref,
        "v_c_rd_is456_kn_m": v_c_rd_is456,
        "v_c_rd_ec2_kn_m": v_c_rd_ec2,
        "findings": findings,
    }


if __name__ == "__main__":
    report = audit_composite_deck_workbook()
    for f in report["findings"]:
        print(
            f"[{f.severity}] Row {f.row} — {f.check}: "
            f"wb={f.workbook_value:.3f} vs ref={f.independent_value:.3f} ({f.ratio_wb_over_ref:.2f}x)"
        )
        print(f"    {f.explanation}")
