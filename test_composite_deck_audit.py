import tempfile
import unittest
from pathlib import Path

import openpyxl

from composite_deck_audit import audit_composite_deck_workbook, ec2_v_rd_c, is456_tau_c
from update_composite_deck import generate_corrected_deck_workbook


class CompositeDeckAuditTests(unittest.TestCase):
    def test_is456_tau_c_table19_benchmark(self):
        # M30 at pt = 1.0% -> IS 456 Table 19 = 0.66 MPa
        self.assertAlmostEqual(is456_tau_c(1.0, 30.0), 0.66, delta=0.02)
        # M20 at pt = 0.15% -> IS 456 Table 19 = 0.28 MPa
        self.assertAlmostEqual(is456_tau_c(0.15, 20.0), 0.28, delta=0.01)

    def test_ec2_vertical_shear_benchmark(self):
        # b_w = 500 mm/m, d_p = 105 mm, A_p = 1500 mm^2/m, fck_cube = 30 MPa (fck_cyl = 24 MPa)
        v_rd_c = ec2_v_rd_c(500.0, 105.0, 1500.0, 30.0)
        self.assertAlmostEqual(v_rd_c, 45.78, delta=0.5)

    def test_audit_detects_verified_workbook_defects_without_modifying_workbook(self):
        wb_path = Path(__file__).resolve().parent / "Composite_steel_deck_slab_design.xlsx"
        mtime_before = wb_path.stat().st_mtime_ns
        report = audit_composite_deck_workbook(wb_path)
        self.assertEqual(wb_path.stat().st_mtime_ns, mtime_before)

        by_row = {f.row: f for f in report["findings"]}
        # Row 90: 1000x unconservative deck bending capacity (6522.73 vs 6.523 kN.m/m -> true UR > 1.0 FAIL)
        self.assertAlmostEqual(by_row[90].ratio_wb_over_ref, 1000.0, places=3)
        self.assertGreater(report["construction_ur_ref"], 1.05)

        # Row 141: algebraic tautology 1000 vs 500 mm/m (2.0x)
        self.assertAlmostEqual(by_row[141].ratio_wb_over_ref, 2.0, places=3)

        # Row 143: vertical shear capacity is > 5x unconservative vs EN 1992-1-1
        self.assertGreater(by_row[143].ratio_wb_over_ref, 5.0)
        self.assertEqual(by_row[143].severity, "CRITICAL")

    def test_generate_corrected_deck_workbook_writes_safe_copy_and_fixes_p0_formulas(self):
        src = Path(__file__).resolve().parent / "Composite_steel_deck_slab_design.xlsx"
        mtime_before = src.stat().st_mtime_ns
        with tempfile.TemporaryDirectory() as tmp:
            dst = Path(tmp) / "deck_corrected.xlsx"
            out = generate_corrected_deck_workbook(src, dst)
            self.assertEqual(src.stat().st_mtime_ns, mtime_before)
            with self.assertRaises(FileExistsError):
                generate_corrected_deck_workbook(src, dst)
            with self.assertRaises(ValueError):
                generate_corrected_deck_workbook(src, src)

            wb = openpyxl.load_workbook(out, data_only=False)
            ws = wb.active
            assert ws is not None
            self.assertEqual(ws["D90"].value, "=D79*D89/1000000")
            self.assertEqual(ws["D128"].value, "=D124-0.42*D126")
            self.assertEqual(ws["D141"].value, "=D16*1000/D15")
            self.assertIn("0.85*SQRT(0.8*D32)", str(ws["D142"].value))
            self.assertEqual(ws["D143"].value, "=D142*D141*D124/1000")


if __name__ == "__main__":
    unittest.main()
