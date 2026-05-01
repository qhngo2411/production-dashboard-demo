"""Generate a mock Excel workbook for the build pipeline demo.

Produces assets/source/mock_workbook.xlsx with the same shape extract.py
expects: a _Meta sheet, a Finishes sheet, an EdgeBands sheet, and one BOM
sheet per product line. The data is fictional and deliberately small —
just enough to look like a real industrial-cabinet BOM workbook.
"""
import pathlib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

ROOT = pathlib.Path(__file__).resolve().parent
OUT = ROOT / "assets" / "source" / "mock_workbook.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

# --- Domain data ---------------------------------------------------------

FINISHES = [
    # name, powder_coat, anodized, stainless, primary_hw, secondary_hw
    ("Slate Grey",    "PC-SG-001", "AN-SG-014", None,        "HW-ZN-01", "HW-ZN-02"),
    ("Charcoal",      "PC-CH-002", "AN-CH-015", None,        "HW-ZN-01", "HW-ZN-02"),
    ("Safety Yellow", "PC-SY-003", None,        None,        "HW-ZN-01", "HW-ZN-02"),
    ("Signal Red",    "PC-SR-004", None,        None,        "HW-ZN-01", "HW-ZN-02"),
    ("Forest Green",  "PC-FG-005", "AN-FG-016", None,        "HW-ZN-01", "HW-ZN-02"),
    ("Navy Blue",     "PC-NB-006", "AN-NB-017", None,        "HW-ZN-01", "HW-ZN-02"),
    ("Brushed Steel", None,        "AN-BS-018", "SS-BS-021", "HW-SS-03", "HW-SS-04"),
    ("Mirror Polish", None,        None,        "SS-MP-022", "HW-SS-03", "HW-SS-04"),
]

EDGE_BANDS = [
    # finish, standard_sku, reinforced_sku
    ("Slate Grey",    "EB-SG-S", "EB-SG-R"),
    ("Charcoal",      "EB-CH-S", "EB-CH-R"),
    ("Safety Yellow", "EB-SY-S", "EB-SY-R"),
    ("Signal Red",    "EB-SR-S", "EB-SR-R"),
    ("Forest Green",  "EB-FG-S", "EB-FG-R"),
    ("Navy Blue",     "EB-NB-S", "EB-NB-R"),
    ("Brushed Steel", "EB-BS-S", "EB-BS-R"),
    ("Mirror Polish", "EB-MP-S", "EB-MP-R"),
]

SIZES = ['24" x 36"', '36" x 48"', '48" x 60"', '60" x 72"']

# Each BOM sheet: components on row 1 (names), row 2 (units), row 3 (item codes),
# rows 4+ are size/config data.  Column A = Size, Column B = Configuration.
BOM_SHEETS = {
    "Workbench": {
        "config_selectable": True,
        "components": [
            ("Frame Steel 14ga",  "ft",  "FR-14"),
            ("Worktop Panel",     "ea",  "WT-PNL"),
            ("Leveling Feet",     "set", "FT-LVL"),
            ("Cross Brace",       "ea",  "CB-STD"),
            ("Hardware Kit",      "kit", "__HW__"),
            ("Edge Banding",      "ft",  "__EB__"),
        ],
    },
    "Tool Cabinet": {
        "config_selectable": True,
        "components": [
            ("Cabinet Body 16ga", "ea",  "CB-16"),
            ("Drawer Slide Set",  "set", "DS-FB"),
            ("Door Panel",        "ea",  "DR-PNL"),
            ("Lock Assembly",     "ea",  "LK-ASM"),
            ("Hardware Kit",      "kit", "__HW__"),
            ("Edge Banding",      "ft",  "__EB__"),
        ],
    },
    "Wall Rack": {
        "config_selectable": False,
        "components": [
            ("Rack Steel 12ga",   "ft",  "RK-12"),
            ("Mount Bracket",     "ea",  "MT-BRK"),
            ("Tool Hooks",        "set", "HK-SET"),
            ("Hardware Kit",      "kit", "__HW__"),
        ],
    },
    "Mobile Cart": {
        "config_selectable": True,
        "components": [
            ("Cart Frame 14ga",   "ft",  "CF-14"),
            ("Caster Set",        "set", "CS-4PK"),
            ("Shelf Panel",       "ea",  "SH-PNL"),
            ("Push Handle",       "ea",  "PH-STD"),
            ("Hardware Kit",      "kit", "__HW__"),
            ("Edge Banding",      "ft",  "__EB__"),
        ],
    },
    "Modular Bin Wall": {
        "config_selectable": False,
        "components": [
            ("Bin Wall Panel",    "ea",  "BW-PNL"),
            ("Bin Set Small",     "set", "BN-SM"),
            ("Bin Set Large",     "set", "BN-LG"),
            ("Mount Rail",        "ft",  "MR-STD"),
            ("Hardware Kit",      "kit", "__HW__"),
        ],
    },
}

# Per-size component values.  Numeric where it makes sense; placeholders
# (__HW__ / __EB__) are resolved by extract.py against the Finishes /
# EdgeBands tables when the user picks a finish at runtime.
def value_for(line: str, comp_name: str, size: str, config: str):
    sz_idx = SIZES.index(size)
    base = {
        "Frame Steel 14ga":  [12, 16, 20, 24][sz_idx],
        "Worktop Panel":     1,
        "Leveling Feet":     1,
        "Cross Brace":       [1, 2, 2, 3][sz_idx],
        "Cabinet Body 16ga": 1,
        "Drawer Slide Set":  [2, 3, 4, 5][sz_idx],
        "Door Panel":        [1, 2, 2, 2][sz_idx],
        "Lock Assembly":     1,
        "Rack Steel 12ga":   [6, 9, 12, 15][sz_idx],
        "Mount Bracket":     [2, 3, 4, 4][sz_idx],
        "Tool Hooks":        1,
        "Cart Frame 14ga":   [10, 14, 18, 22][sz_idx],
        "Caster Set":        1,
        "Shelf Panel":       [1, 2, 2, 3][sz_idx],
        "Push Handle":       1,
        "Bin Wall Panel":    [1, 1, 2, 2][sz_idx],
        "Bin Set Small":     [1, 2, 2, 3][sz_idx],
        "Bin Set Large":     [0, 1, 1, 2][sz_idx],
        "Mount Rail":        [4, 6, 8, 10][sz_idx],
        "Hardware Kit":      "__HW__",
        "Edge Banding":      ([6, 9, 12, 15][sz_idx]
                              if config == "Standard"
                              else [8, 12, 16, 20][sz_idx]),
    }
    return base.get(comp_name)


# --- Workbook construction ----------------------------------------------

HEADER_FONT = Font(bold=True, size=11)
HEADER_FILL = PatternFill("solid", fgColor="E8EEF7")


def style_header(ws, row=1):
    for c in ws[row]:
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="left", vertical="center")


def main():
    wb = Workbook()
    wb.remove(wb.active)

    # _Meta -------------------------------------------------------------
    ws = wb.create_sheet("_Meta")
    ws.append(["Field", "Value"])
    ws.append(["Workbook Version", "Demo 1.0"])
    ws.append(["Last Updated", "2026-01-15"])
    ws.append(["Editor", "Atlas Manufacturing Co. Demo"])
    ws.append(["Notes", "Fictional dataset for portfolio demo. Not real product data."])
    style_header(ws)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 60

    # Finishes ----------------------------------------------------------
    ws = wb.create_sheet("Finishes")
    ws.append([
        "Finish", "Powder Coat SKU", "Anodized SKU", "Stainless SKU",
        "Primary Hardware Kit", "Secondary Hardware Kit",
    ])
    for row in FINISHES:
        ws.append(list(row))
    style_header(ws)
    for col, w in zip("ABCDEF", [18, 20, 20, 20, 24, 24]):
        ws.column_dimensions[col].width = w

    # EdgeBands ---------------------------------------------------------
    ws = wb.create_sheet("EdgeBands")
    ws.append(["Finish", "Standard SKU", "Reinforced SKU"])
    for row in EDGE_BANDS:
        ws.append(list(row))
    style_header(ws)
    for col, w in zip("ABC", [18, 18, 18]):
        ws.column_dimensions[col].width = w

    # BOM sheets --------------------------------------------------------
    for line, spec in BOM_SHEETS.items():
        ws = wb.create_sheet(line)
        comps = spec["components"]
        config_sel = spec["config_selectable"]

        # Row 1: column headers (Size, [Config], component names)
        header = ["Size"] + (["Configuration"] if config_sel else []) + [c[0] for c in comps]
        ws.append(header)
        # Row 2: units
        units_row = ["", *(["",] if config_sel else []), *[c[1] for c in comps]]
        ws.append(units_row)
        # Row 3: item codes
        items_row = ["", *(["",] if config_sel else []), *[c[2] for c in comps]]
        ws.append(items_row)

        # Data rows
        configs = ["Standard", "Reinforced"] if config_sel else ["Standard"]
        for size in SIZES:
            for cfg in configs:
                row = [size]
                if config_sel:
                    row.append(cfg)
                for c in comps:
                    row.append(value_for(line, c[0], size, cfg))
                ws.append(row)

        style_header(ws)
        ws.freeze_panes = "A4"
        ws.column_dimensions["A"].width = 16
        if config_sel:
            ws.column_dimensions["B"].width = 14

    wb.save(str(OUT))
    print(f"Wrote {OUT}  ({OUT.stat().st_size:,} bytes)")
    print(f"  Sheets: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()
