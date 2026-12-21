"""Generate a corrected review copy of Composite_steel_deck_slab_design.xlsx.

Preserves the tracked source workbook untouched (per AGENTS.md) and writes a new
review copy under generated/Composite_steel_deck_slab_design_Corrected.xlsx with
independently verified P0/P1 formula corrections:
  - Row 90  (P0, 1000x): =D79*D89/1000000  (removes extraneous *1000)
  - Row 128 (P1):        =D124-0.42*D126   (matches IS 456 Cl. 38.1 0.36*fck block in Row 126)
  - Row 141 (P0, 2x):    =D16*1000/D15     (concrete rib trough width b_o * 1000 / b_r)
  - Row 142 (P0, 2.39x): IS 456:2000 Table 19 analytical tau_c formula
  - Row 143 (P0, ~5x):   =D142*D141*D124/1000 (uses rib width D141 instead of hardcoded 1000)
"""

from __future__ import annotations

from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent
SOURCE_WORKBOOK = ROOT / "Composite_steel_deck_slab_design.xlsx"
OUTPUT_DIR = ROOT / "generated"
OUTPUT_WORKBOOK = OUTPUT_DIR / "Composite_steel_deck_slab_design_Corrected.xlsx"

IS456_TAU_C_FORMULA = (
    "=0.85*SQRT(0.8*D32)*(SQRT(1+5*MAX(1,0.8*D32/(6.89*MIN(3,MAX(0.15,100*D73/(D141*D124))))))-1)"
    "/(6*MAX(1,0.8*D32/(6.89*MIN(3,MAX(0.15,100*D73/(D141*D124))))))"
)


def generate_corrected_deck_workbook(
    source_path: Path = SOURCE_WORKBOOK,
    output_path: Path = OUTPUT_WORKBOOK,
    *,
    overwrite: bool = False,
) -> Path:
    src = Path(source_path).resolve()
    dst = Path(output_path).resolve()
    if dst == src:
        raise ValueError("Refusing to overwrite tracked source workbook.")
    if dst.exists() and not overwrite:
        raise FileExistsError(f"Output workbook already exists: {dst}")

    dst.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(src)
    ws = wb.active
    if ws is None:
        raise ValueError(f"Workbook '{src}' has no active worksheet.")

    ws["D90"] = "=D79*D89/1000000"
    ws["D128"] = "=D124-0.42*D126"
    ws["D141"] = "=D16*1000/D15"
    ws["D142"] = IS456_TAU_C_FORMULA
    ws["D143"] = "=D142*D141*D124/1000"

    wb.save(dst)
    return dst


if __name__ == "__main__":
    out = generate_corrected_deck_workbook(overwrite=False)
    print(f"Generated corrected composite deck review workbook at {out}")
