"""Independent verification of IS 801:1975 formulas written by update_excel.py
against the official STAAD.Pro verification benchmark in this repository
(V. IS 801-Zee with lips having axial compression and bending.pdf)."""
import math
import unittest

import openpyxl

KGF_CM2_PER_MPA = 10.197162


def is801_effective_width_ratio(w_over_t: float, f_mpa: float) -> tuple[float, float]:
    """IS 801:1975 Cl. 5.2.1.1(a) effective width ratio rho for stiffened elements."""
    f_kgf = f_mpa * KGF_CM2_PER_MPA
    lim = 1435.0 / math.sqrt(f_kgf)
    if w_over_t <= lim:
        return lim, 1.0
    rho = (2120.0 / math.sqrt(f_kgf)) * (1.0 / w_over_t) * (1.0 - 465.0 / (w_over_t * math.sqrt(f_kgf)))
    return lim, rho


def is801_lip_imin_mm4(w_over_t: float, t_mm: float, f_mpa: float) -> float:
    """IS 801:1975 Cl. 5.2.2.1 minimum lip moment of inertia (mm^4)."""
    f_kgf = f_mpa * KGF_CM2_PER_MPA
    rad = max(0.0, w_over_t ** 2 - 281200.0 / f_kgf)
    return max(9.2 * t_mm ** 4, 1.83 * t_mm ** 4 * math.sqrt(rad))


def is801_allowable_shear_mpa(h_over_t: float, fy_mpa: float) -> float:
    """IS 801:1975 Cl. 6.4.1 allowable average web shear stress (MPa)."""
    fy_kgf = fy_mpa * KGF_CM2_PER_MPA
    trans = 4590.0 / math.sqrt(fy_kgf)
    if h_over_t <= trans:
        fv_kgf = 1275.0 * math.sqrt(fy_kgf) / h_over_t
    else:
        fv_kgf = 5850000.0 / (h_over_t ** 2)
    return min(0.4 * fy_mpa, fv_kgf / KGF_CM2_PER_MPA)


def is801_ltb_z_mpa(L_mm: float, Zxx_mm3: float, d_mm: float, Iyc_mm4: float, E_mpa: float, fy_mpa: float, Cb: float = 1.0) -> float:
    """IS 801:1975 Cl. 6.3(b) allowable LTB stress for Z-sections (MPa)."""
    P = (L_mm ** 2 * Zxx_mm3) / (d_mm * Iyc_mm4)
    lim1 = 0.18 * math.pi ** 2 * E_mpa * Cb / fy_mpa
    lim2 = 0.90 * math.pi ** 2 * E_mpa * Cb / fy_mpa
    if P < lim1:
        return 0.6 * fy_mpa
    if P < lim2:
        return (2.0 / 3.0) * fy_mpa - (fy_mpa ** 2 * P) / (2.7 * math.pi ** 2 * E_mpa * Cb)
    return 0.3 * math.pi ** 2 * E_mpa * Cb / P


class IS801BenchmarkTests(unittest.TestCase):
    def test_pdf_p2_effective_width_benchmark(self):
        # V. IS 801-Zee PDF p. 2: Fy = 350 MPa -> Fc = 210 MPa (2141.4 kgf/cm^2)
        # h = 112.3 mm, t = 2.55 mm -> h/t = 44.02; PDF gives (w/t)_lim = 31.0, h_eff = 90.15 mm.
        lim, rho = is801_effective_width_ratio(44.02, 210.0)
        self.assertAlmostEqual(lim, 31.01, places=1)
        h_eff_mm = rho * 112.3
        self.assertAlmostEqual(h_eff_mm, 90.15, delta=0.15)

    def test_pdf_p3_ltb_z_section_benchmark(self):
        # V. IS 801-Zee PDF p. 3: L = 2000 mm, Zxx = 21600 mm^3, d = 125 mm,
        # Iyc = 15.14e4 mm^4, E = 203400 MPa, Fy = 350 MPa, Cb = 1.0 -> Fb,LT = 130.1 MPa.
        fb_lt = is801_ltb_z_mpa(2000.0, 21600.0, 125.0, 15.14e4, 203400.0, 350.0, 1.0)
        self.assertAlmostEqual(fb_lt, 130.13, delta=0.25)

    def test_pdf_p4_shear_stress_benchmark_and_slender_continuity(self):
        # V. IS 801-Zee PDF p. 4: Fy = 350 MPa, h/t = 47.02 -> inelastic Fv = 159.0 MPa, capped at 0.4*350 = 140 MPa.
        self.assertAlmostEqual(is801_allowable_shear_mpa(47.02, 350.0), 140.0, places=4)
        # Slender web h/t = 120, Fy = 250 MPa -> elastic branch = 5850000/(120^2)/10.197162 = 39.84 MPa
        # (old formula 1275000/120^2 = 88.54 MPa was 2.22x unconservative!)
        self.assertAlmostEqual(is801_allowable_shear_mpa(120.0, 250.0), 39.84, delta=0.05)

    def test_lip_imin_floor_and_units(self):
        # Compact flange (w/t = 10, t = 2 mm, f = 150 MPa): governed by 9.2 * t^4 = 147.2 mm^4
        self.assertAlmostEqual(is801_lip_imin_mm4(10.0, 2.0, 150.0), 9.2 * 16.0, places=6)
        # Slender flange (w/t = 40, t = 2 mm, f = 150 MPa): sqrt(1600 - 183.84) = 37.63 -> 1.83 * 16 * 37.63 = 1101.9 mm^4
        self.assertAlmostEqual(is801_lip_imin_mm4(40.0, 2.0, 150.0), 1101.9, delta=0.5)

    def test_update_excel_writes_si_converted_formulas(self):
        # Verify the generated candidate workbook contains the SI-converted IS 801 formulas
        from pathlib import Path
        candidate = Path(__file__).resolve().parent / "generated" / "Z-Purlin_Excel_Corrected.xlsx"
        if not candidate.exists():
            self.skipTest("Run update_excel.py first to inspect generated workbook.")
        wb = openpyxl.load_workbook(candidate, data_only=False)
        ws = wb["Z-Purlin Design"]
        self.assertIn("10.197162", str(ws["D53"].value))
        self.assertIn("10.197162", str(ws["D55"].value))
        self.assertIn("9.2*(D27^4)", str(ws["D61"].value))
        self.assertIn("5850000", str(ws["D138"].value))
        wb.close()


if __name__ == "__main__":
    unittest.main()
