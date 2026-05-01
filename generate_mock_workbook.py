"""Generate the mock Excel workbook for the dashboard demo.

Writes assets/source/mock_workbook.xlsx with the shape extract.py expects:
  _Meta       — workbook version + provenance
  Finishes    — 16 finishes, each with a code, color hex, and per-finish-type SKUs
  EdgeBands   — Standard/Reinforced SKU per finish
  _Pricing    — unit price + lead time per (component, finish_type)
  _Mounting   — which components apply to Floor / Wall / Mobile mounting
  <BOMs>      — one sheet per product line (Workbench, Tool Cabinet, …)

The data is fictional and deliberately small but rich enough that every
input in the dashboard visibly changes the output.
"""
import pathlib
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

ROOT = pathlib.Path(__file__).resolve().parent
OUT = ROOT / "assets" / "source" / "mock_workbook.xlsx"
OUT.parent.mkdir(parents=True, exist_ok=True)

# --- Domain data ---------------------------------------------------------

# (name, code, color_hex, powder_coat, anodized, stainless, primary_hw, secondary_hw)
FINISHES = [
    ("Slate Grey",       "SG",  "#4a5568", "PC-SG-001", "AN-SG-014",  None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Charcoal",         "CH",  "#2d3748", "PC-CH-002", "AN-CH-015",  None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Safety Yellow",    "SY",  "#f6ad2b", "PC-SY-003", None,         None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Signal Red",       "SR",  "#c53030", "PC-SR-004", None,         None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Forest Green",     "FG",  "#2f5d3a", "PC-FG-005", "AN-FG-016",  None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Navy Blue",        "NB",  "#23395d", "PC-NB-006", "AN-NB-017",  None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Brushed Steel",    "BS",  "#a0aec0", None,        "AN-BS-018",  "SS-BS-021",  "HW-SS-03", "HW-SS-04-PRO"),
    ("Mirror Polish",    "MP",  "#cbd5e0", None,        None,         "SS-MP-022",  "HW-SS-03", "HW-SS-04-PRO"),
    # New finishes (round 2 expansion) ---------------------------------
    ("Hammertone Bronze","HB",  "#7c5a3a", "PC-HB-007", "AN-HB-019",  None,         "HW-BR-05", "HW-BR-06-PRO"),
    ("Matte Black",      "MB",  "#1a202c", "PC-MB-008", "AN-MB-020",  None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Arctic White",     "AW",  "#f7fafc", "PC-AW-009", None,         None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Industrial Cream", "IC",  "#ede2c6", "PC-IC-010", None,         None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Cobalt Blue",      "CB",  "#1e4cb1", "PC-CB-011", "AN-CB-023",  None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Teal",             "TL",  "#218380", "PC-TL-012", "AN-TL-024",  None,         "HW-ZN-01", "HW-ZN-02-PRO"),
    ("Stainless 304",    "S4",  "#a8b2bd", None,        None,         "SS-304-025", "HW-SS-03", "HW-SS-04-PRO"),
    ("Stainless 316",    "S6",  "#9ca3ad", None,        None,         "SS-316-026", "HW-SS-07", "HW-SS-08-PRO"),
]

EDGE_BANDS = [(name, f"EB-{code}-S", f"EB-{code}-R")
              for (name, code, *_rest) in FINISHES]

SIZES = ['24" x 36"', '36" x 48"', '48" x 60"', '60" x 72"']

# Each BOM sheet: row 1 = headers, row 2 = units, row 3 = item-code base,
# rows 4+ = data (Size, [Configuration], component values).
# Item codes use placeholder tokens that extract.py / the dashboard JS
# resolve at render time:
#   __HW__       → finish.primary_hardware (or secondary if Hardware Tier=Premium)
#   __EB__       → edge_bands.standard|reinforced[finish]
#   __STRUCT__   → finish.<finish_type>_sku  (Powder Coat / Anodized / Stainless variant)
#   prefix:base  → "{base}-{finish_code}" suffix at render time (e.g. "WT-PNL" → "WT-PNL-SG")
#
# Placing the structural component first lets the BOM table read top-down
# from "what's the bones" to "what fastens it together".
BOM_SHEETS = {
    "Workbench": {
        "config_selectable": True,
        "structural": "Frame Steel 14ga",
        "components": [
            # (name, unit, item_code_base)
            ("Frame Steel 14ga",   "ft",  "__STRUCT__"),
            ("Worktop Panel",      "ea",  "WT-PNL"),
            ("Backsplash",         "ea",  "BK-SPL"),
            ("Lower Shelf",        "ea",  "LW-SHF"),
            ("Pegboard Insert",    "ea",  "PG-INS"),
            ("Power Strip Bracket","ea",  "PW-BRK"),
            ("Cross Brace",        "ea",  "CB-STD"),
            ("Leveling Feet",      "set", "FT-LVL"),
            ("Caster Set",         "set", "CS-4PK"),
            ("Wall Bracket",       "set", "WB-2PK"),
            ("Hardware Kit",       "kit", "__HW__"),
            ("Edge Banding",       "ft",  "__EB__"),
        ],
    },
    "Tool Cabinet": {
        "config_selectable": True,
        "structural": "Cabinet Body 16ga",
        "components": [
            ("Cabinet Body 16ga",  "ea",  "__STRUCT__"),
            ("Drawer Slide Set",   "set", "DS-FB"),
            ("Door Panel",         "ea",  "DR-PNL"),
            ("Lock Assembly",      "ea",  "LK-ASM"),
            ("Top Mat",            "ea",  "TP-MAT"),
            ("Side Hook Strip",    "ea",  "SH-HOOK"),
            ("Drawer Liner",       "set", "DR-LIN"),
            ("Leveling Feet",      "set", "FT-LVL"),
            ("Caster Set",         "set", "CS-4PK"),
            ("Wall Bracket",       "set", "WB-2PK"),
            ("Hardware Kit",       "kit", "__HW__"),
            ("Edge Banding",       "ft",  "__EB__"),
        ],
    },
    "Wall Rack": {
        "config_selectable": False,
        "structural": "Rack Steel 12ga",
        "components": [
            ("Rack Steel 12ga",    "ft",  "__STRUCT__"),
            ("Mount Bracket",      "ea",  "MT-BRK"),
            ("Backplate",          "ea",  "BK-PLT"),
            ("Spacer Set",         "set", "SP-SET"),
            ("Tool Hooks",         "set", "HK-SET"),
            ("Anti-Slip Grip",     "ea",  "AS-GRP"),
            ("Wall Bracket",       "set", "WB-2PK"),
            ("Hardware Kit",       "kit", "__HW__"),
        ],
    },
    "Mobile Cart": {
        "config_selectable": True,
        "structural": "Cart Frame 14ga",
        "components": [
            ("Cart Frame 14ga",    "ft",  "__STRUCT__"),
            ("Shelf Panel",        "ea",  "SH-PNL"),
            ("Push Handle",        "ea",  "PH-STD"),
            ("Tray Insert",        "ea",  "TR-INS"),
            ("Brake Lever",        "ea",  "BK-LVR"),
            ("Bumper Strip",       "ft",  "BP-STR"),
            ("Caster Set",         "set", "CS-4PK"),
            ("Leveling Feet",      "set", "FT-LVL"),
            ("Hardware Kit",       "kit", "__HW__"),
            ("Edge Banding",       "ft",  "__EB__"),
        ],
    },
    "Modular Bin Wall": {
        "config_selectable": False,
        "structural": "Bin Wall Panel",
        "components": [
            ("Bin Wall Panel",     "ea",  "__STRUCT__"),
            ("Bin Set Small",      "set", "BN-SM"),
            ("Bin Set Large",      "set", "BN-LG"),
            ("Mount Rail",         "ft",  "MR-STD"),
            ("Label Strip",        "ft",  "LB-STR"),
            ("Divider Set",        "set", "DV-SET"),
            ("Anti-Tip Strap",     "ea",  "AT-STR"),
            ("Floor Stand",        "ea",  "FL-STD"),
            ("Wall Bracket",       "set", "WB-2PK"),
            ("Hardware Kit",       "kit", "__HW__"),
        ],
    },
}

# Per-size base values (before mounting filter / Hardware Tier).
# Structural components scale roughly with size; accessories step.
def value_for(comp_name: str, size: str, config: str):
    sz_idx = SIZES.index(size)
    base = {
        # Structural
        "Frame Steel 14ga":  [12, 16, 20, 24][sz_idx],
        "Cabinet Body 16ga": 1,
        "Rack Steel 12ga":   [6,  9, 12, 15][sz_idx],
        "Cart Frame 14ga":   [10, 14, 18, 22][sz_idx],
        "Bin Wall Panel":    [1,  1,  2,  2][sz_idx],

        # Worktops / panels
        "Worktop Panel":     1,
        "Backsplash":        1,
        "Lower Shelf":       [0, 1, 1, 2][sz_idx],
        "Pegboard Insert":   [0, 0, 1, 1][sz_idx],
        "Shelf Panel":       [1, 2, 2, 3][sz_idx],
        "Door Panel":        [1, 2, 2, 2][sz_idx],
        "Backplate":         [1, 1, 2, 2][sz_idx],
        "Top Mat":           1,

        # Hardware-ish
        "Drawer Slide Set":  [2, 3, 4, 5][sz_idx],
        "Lock Assembly":     1,
        "Side Hook Strip":   [1, 2, 2, 3][sz_idx],
        "Drawer Liner":      1,
        "Push Handle":       1,
        "Brake Lever":       [1, 2, 2, 2][sz_idx],
        "Tray Insert":       [1, 1, 2, 2][sz_idx],
        "Power Strip Bracket": 1,

        # Mounting / feet / casters / brackets
        "Cross Brace":       [1, 2, 2, 3][sz_idx],
        "Leveling Feet":     1,
        "Caster Set":        1,
        "Wall Bracket":      [1, 1, 2, 2][sz_idx],
        "Mount Bracket":     [2, 3, 4, 4][sz_idx],
        "Spacer Set":        1,
        "Mount Rail":        [4, 6, 8, 10][sz_idx],
        "Floor Stand":       1,
        "Anti-Tip Strap":    [1, 1, 2, 2][sz_idx],
        "Anti-Slip Grip":    [2, 3, 4, 4][sz_idx],

        # Bins
        "Bin Set Small":     [1, 2, 2, 3][sz_idx],
        "Bin Set Large":     [0, 1, 1, 2][sz_idx],
        "Tool Hooks":        1,
        "Label Strip":       [3, 5, 7, 9][sz_idx],
        "Divider Set":       [1, 1, 2, 2][sz_idx],
        "Bumper Strip":      [4, 6, 8, 10][sz_idx],

        # Hardware Kit quantity is always 1; its item code comes from the
        # __HW__ token in the items row (resolved at render against the
        # picked finish + Hardware Tier).
        "Hardware Kit":      1,
        "Edge Banding":      ([6, 9, 12, 15][sz_idx]
                              if config == "Standard"
                              else [8, 12, 16, 20][sz_idx]),
    }
    return base.get(comp_name)

# --- Pricing ---
# (component, finish_type) → (unit_price_usd, lead_time_days)
# Finish type "—" means "not finish-dependent" (covers most non-structural rows).
# Powder Coat = cheapest & fastest, Anodized mid, Stainless premium & slowest.
DEFAULT_PRICES = {
    "Frame Steel 14ga":   {"—": (8.50, 5)},
    "Cabinet Body 16ga":  {"—": (240.00, 7)},
    "Rack Steel 12ga":    {"—": (12.00, 5)},
    "Cart Frame 14ga":    {"—": (10.50, 5)},
    "Bin Wall Panel":     {"—": (95.00, 6)},
    "Worktop Panel":      {"—": (180.00, 6)},
    "Backsplash":         {"—": (45.00, 4)},
    "Lower Shelf":        {"—": (62.00, 5)},
    "Pegboard Insert":    {"—": (38.00, 4)},
    "Shelf Panel":        {"—": (52.00, 5)},
    "Door Panel":         {"—": (74.00, 6)},
    "Backplate":          {"—": (28.00, 4)},
    "Top Mat":            {"—": (22.00, 3)},
    "Drawer Slide Set":   {"—": (34.00, 4)},
    "Lock Assembly":      {"—": (48.00, 5)},
    "Side Hook Strip":    {"—": (14.00, 3)},
    "Drawer Liner":       {"—": (18.00, 3)},
    "Push Handle":        {"—": (26.00, 3)},
    "Brake Lever":        {"—": (12.00, 3)},
    "Tray Insert":        {"—": (24.00, 3)},
    "Power Strip Bracket":{"—": (16.00, 3)},
    "Cross Brace":        {"—": (9.00, 4)},
    "Leveling Feet":      {"—": (22.00, 3)},
    "Caster Set":         {"—": (54.00, 4)},
    "Wall Bracket":       {"—": (18.00, 3)},
    "Mount Bracket":      {"—": (11.00, 4)},
    "Spacer Set":         {"—": (7.50, 3)},
    "Mount Rail":         {"—": (4.20, 4)},
    "Floor Stand":        {"—": (88.00, 6)},
    "Anti-Tip Strap":     {"—": (9.00, 3)},
    "Anti-Slip Grip":     {"—": (3.50, 2)},
    "Bin Set Small":      {"—": (42.00, 4)},
    "Bin Set Large":      {"—": (68.00, 5)},
    "Tool Hooks":         {"—": (16.00, 3)},
    "Label Strip":        {"—": (1.80, 2)},
    "Divider Set":        {"—": (12.00, 3)},
    "Bumper Strip":       {"—": (2.90, 2)},
    "Hardware Kit":       {"—": (32.00, 4)},
    "Edge Banding":       {"—": (1.10, 3)},
}

# Structural overrides: per-finish-type pricing & lead time.
# (Powder Coat = cheap/fast; Anodized = mid; Stainless = premium/slow.)
def _struct_prices(base_powder: float, base_lead: int):
    return {
        "Powder Coat": (base_powder,        base_lead),
        "Anodized":    (round(base_powder * 1.45, 2), base_lead + 4),
        "Stainless":   (round(base_powder * 2.10, 2), base_lead + 7),
    }

DEFAULT_PRICES["Frame Steel 14ga"]   = _struct_prices(8.50,   5)
DEFAULT_PRICES["Cabinet Body 16ga"]  = _struct_prices(240.00, 7)
DEFAULT_PRICES["Rack Steel 12ga"]    = _struct_prices(12.00,  5)
DEFAULT_PRICES["Cart Frame 14ga"]    = _struct_prices(10.50,  5)
DEFAULT_PRICES["Bin Wall Panel"]     = _struct_prices(95.00,  6)

# --- Mounting applicability ---
# component → (floor, wall, mobile)  1 = applies, 0 = hide for that mounting
MOUNTING = {
    "Caster Set":      (0, 0, 1),
    "Leveling Feet":   (1, 0, 0),
    "Wall Bracket":    (0, 1, 0),
    "Floor Stand":     (1, 0, 0),
    "Anti-Tip Strap":  (1, 1, 0),
    "Brake Lever":     (0, 0, 1),
    "Bumper Strip":    (0, 0, 1),
    "Mount Bracket":   (0, 1, 0),
    # Everything not listed defaults to applies-to-all (1,1,1) at extract time.
}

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
    ws.append(["Workbook Version", "Demo 2.0"])
    ws.append(["Last Updated", "2026-04-30"])
    ws.append(["Editor", "Atlas Manufacturing Co. (demo)"])
    ws.append(["Notes", "Fictional dataset for portfolio demo. Not real product data."])
    style_header(ws)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 60

    # Finishes ----------------------------------------------------------
    ws = wb.create_sheet("Finishes")
    ws.append([
        "Finish", "Code", "Color Hex",
        "Powder Coat SKU", "Anodized SKU", "Stainless SKU",
        "Primary Hardware Kit", "Secondary Hardware Kit",
    ])
    for row in FINISHES:
        ws.append(list(row))
    style_header(ws)
    for col, w in zip("ABCDEFGH", [18, 8, 12, 18, 18, 18, 24, 26]):
        ws.column_dimensions[col].width = w

    # EdgeBands ---------------------------------------------------------
    ws = wb.create_sheet("EdgeBands")
    ws.append(["Finish", "Standard SKU", "Reinforced SKU"])
    for row in EDGE_BANDS:
        ws.append(list(row))
    style_header(ws)
    for col, w in zip("ABC", [20, 18, 18]):
        ws.column_dimensions[col].width = w

    # _Pricing ----------------------------------------------------------
    ws = wb.create_sheet("_Pricing")
    ws.append(["Component", "Finish Type", "Unit Price USD", "Lead Time Days"])
    for comp, by_type in DEFAULT_PRICES.items():
        for ftype, (price, lead) in by_type.items():
            ws.append([comp, ftype, price, lead])
    style_header(ws)
    for col, w in zip("ABCD", [26, 14, 16, 16]):
        ws.column_dimensions[col].width = w

    # _Mounting ---------------------------------------------------------
    ws = wb.create_sheet("_Mounting")
    ws.append(["Component", "Floor", "Wall", "Mobile"])
    # Emit a row for every component referenced anywhere; default to all-1.
    all_comps = set()
    for spec in BOM_SHEETS.values():
        for c in spec["components"]:
            all_comps.add(c[0])
    for comp in sorted(all_comps):
        floor, wall, mobile = MOUNTING.get(comp, (1, 1, 1))
        ws.append([comp, floor, wall, mobile])
    style_header(ws)
    for col, w in zip("ABCD", [26, 8, 8, 8]):
        ws.column_dimensions[col].width = w

    # BOM sheets --------------------------------------------------------
    for line, spec in BOM_SHEETS.items():
        ws = wb.create_sheet(line)
        comps = spec["components"]
        config_sel = spec["config_selectable"]

        header = ["Size"] + (["Configuration"] if config_sel else []) + [c[0] for c in comps]
        ws.append(header)
        units_row = ["", *(["",] if config_sel else []), *[c[1] for c in comps]]
        ws.append(units_row)
        items_row = ["", *(["",] if config_sel else []), *[c[2] for c in comps]]
        ws.append(items_row)

        configs = ["Standard", "Reinforced"] if config_sel else ["Standard"]
        for size in SIZES:
            for cfg in configs:
                row = [size]
                if config_sel:
                    row.append(cfg)
                for c in comps:
                    row.append(value_for(c[0], size, cfg))
                ws.append(row)

        style_header(ws)
        ws.freeze_panes = "A4"
        ws.column_dimensions["A"].width = 18
        if config_sel:
            ws.column_dimensions["B"].width = 14

    wb.save(str(OUT))
    print(f"Wrote {OUT}  ({OUT.stat().st_size:,} bytes)")
    print(f"  Sheets: {', '.join(wb.sheetnames)}")
    print(f"  Finishes: {len(FINISHES)}")
    print(f"  Edge Bands: {len(EDGE_BANDS)}")
    print(f"  BOMs: {len(BOM_SHEETS)} ({sum(len(s['components']) for s in BOM_SHEETS.values())} components total)")


if __name__ == "__main__":
    main()
