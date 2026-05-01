"""Extract the mock workbook into data.json for the dashboard.

Reads assets/source/mock_workbook.xlsx and emits a JSON document with:
  bom_types     : list of product-line names
  finishes      : { name: { code, color_hex, powder_coat_sku, anodized_sku,
                            stainless_sku, primary_hardware, secondary_hardware } }
  edge_bands    : { "standard"/"reinforced": { finish_name: sku } }
  pricing       : { component: { finish_type|"—": { price, lead } } }
  mounting      : { component: { floor, wall, mobile } } — booleans
  boms          : { product_line: { config_selectable, structural,
                                    components, rows } }
  workbook_meta : flat dict from _Meta sheet

The schema mirrors what template.html expects, so build.py drops the
result straight in via the /*__DATA__*/ sentinel.
"""
import json
import math
import pathlib

import openpyxl

ROOT = pathlib.Path(__file__).resolve().parent
SRC = ROOT / "assets" / "source" / "mock_workbook.xlsx"
OUT = ROOT / "data.json"

RESERVED_SHEETS = {"_Meta", "Finishes", "EdgeBands", "_Pricing", "_Mounting"}

# Map a component name to which structural slot it owns per BOM. We don't
# need this in extract (BOM sheet itself names its structural component),
# but we surface it under boms[line]["structural"] for the JS to consume.
STRUCTURAL_OVERRIDES = {
    "Workbench":          "Frame Steel 14ga",
    "Tool Cabinet":       "Cabinet Body 16ga",
    "Wall Rack":          "Rack Steel 12ga",
    "Mobile Cart":        "Cart Frame 14ga",
    "Modular Bin Wall":   "Bin Wall Panel",
}


def cell(v):
    if v is None:
        return None
    if isinstance(v, float) and math.isnan(v):
        return None
    if isinstance(v, str):
        s = v.strip()
        return s if s else None
    return v


def read_meta(wb) -> dict:
    if "_Meta" not in wb.sheetnames:
        return {}
    ws = wb["_Meta"]
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        out[str(row[0])] = row[1] if len(row) > 1 else None
    return out


def read_finishes(wb) -> dict:
    """Finishes sheet → { name: { code, color_hex, ...skus, hardware } }."""
    ws = wb["Finishes"]
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = cell(row[0]) if row else None
        if not name:
            continue
        vals = list(row) + [None] * (8 - len(row))
        out[name] = {
            "code":               cell(vals[1]),
            "color_hex":          cell(vals[2]),
            "powder_coat_sku":    cell(vals[3]),
            "anodized_sku":       cell(vals[4]),
            "stainless_sku":      cell(vals[5]),
            "primary_hardware":   cell(vals[6]),
            "secondary_hardware": cell(vals[7]),
        }
    return out


def read_edge_bands(wb) -> dict:
    ws = wb["EdgeBands"]
    standard, reinforced = {}, {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = cell(row[0]) if row else None
        if not name:
            continue
        vals = list(row) + [None] * (3 - len(row))
        standard[name]   = cell(vals[1])
        reinforced[name] = cell(vals[2])
    return {"standard": standard, "reinforced": reinforced}


def read_pricing(wb) -> dict:
    """{component: {finish_type: {"price": float, "lead": int}}}."""
    if "_Pricing" not in wb.sheetnames:
        return {}
    ws = wb["_Pricing"]
    out: dict = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        comp  = cell(row[0])
        ftype = cell(row[1]) or "—"
        price = cell(row[2])
        lead  = cell(row[3])
        out.setdefault(comp, {})[ftype] = {
            "price": float(price) if price is not None else None,
            "lead":  int(lead)    if lead  is not None else None,
        }
    return out


def read_mounting(wb) -> dict:
    """{component: {"floor": bool, "wall": bool, "mobile": bool}}."""
    if "_Mounting" not in wb.sheetnames:
        return {}
    ws = wb["_Mounting"]
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        out[cell(row[0])] = {
            "floor":  bool(cell(row[1])),
            "wall":   bool(cell(row[2])),
            "mobile": bool(cell(row[3])),
        }
    return out


def parse_bom_sheet(name: str, ws) -> dict:
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 4:
        return {"config_selectable": False, "structural": None,
                "components": [], "rows": []}

    headers = [cell(x) for x in rows[0]]
    units   = [cell(x) for x in rows[1]]
    items   = [cell(x) for x in rows[2]]

    config_selectable = (
        len(headers) > 1 and (headers[1] or "").lower() == "configuration"
    )
    if not config_selectable:
        for r in rows[3:]:
            v = cell(r[1]) if len(r) > 1 else None
            if v in ("Standard", "Reinforced"):
                config_selectable = True
                break

    data_start = 2 if config_selectable else 1
    components = []
    for i in range(data_start, len(headers)):
        if headers[i] is None:
            continue
        components.append({
            "col":  i,
            "name": headers[i],
            "unit": units[i]  if i < len(units)  else None,
            "item": items[i]  if i < len(items)  else None,
        })

    data_rows = []
    for r in rows[3:]:
        size = cell(r[0])
        if not size:
            continue
        config = cell(r[1]) if config_selectable else "Standard"
        values = {}
        for c in components:
            v = cell(r[c["col"]]) if len(r) > c["col"] else None
            values[c["name"]] = v
        data_rows.append({"size": size, "config": config, "values": values})

    return {
        "config_selectable": config_selectable,
        "structural": STRUCTURAL_OVERRIDES.get(name),
        "components": [
            {"name": c["name"], "unit": c["unit"], "item": c["item"]}
            for c in components
        ],
        "rows": data_rows,
    }


def main() -> None:
    if not SRC.exists():
        raise SystemExit(
            f"Source workbook not found: {SRC}\n"
            f"Run `python generate_mock_workbook.py` first."
        )

    wb = openpyxl.load_workbook(str(SRC), data_only=True, read_only=True)

    finishes   = read_finishes(wb)
    edge_bands = read_edge_bands(wb)
    pricing    = read_pricing(wb)
    mounting   = read_mounting(wb)
    meta       = read_meta(wb)

    bom_sheets = [s for s in wb.sheetnames if s not in RESERVED_SHEETS]
    boms = {name: parse_bom_sheet(name, wb[name]) for name in bom_sheets}

    wb.close()

    data = {
        "bom_types":     bom_sheets,
        "finishes":      finishes,
        "edge_bands":    edge_bands,
        "pricing":       pricing,
        "mounting":      mounting,
        "boms":          boms,
        "workbook_meta": meta,
    }
    OUT.write_text(
        json.dumps(data, indent=2, ensure_ascii=False, default=str),
        encoding="utf-8",
    )

    print(f"Wrote {OUT.name}")
    print(f"  finishes       : {len(finishes)}")
    print(f"  edge_bands     : {len(edge_bands['standard'])} standard, "
          f"{len(edge_bands['reinforced'])} reinforced")
    print(f"  pricing        : {len(pricing)} components priced")
    print(f"  mounting       : {len(mounting)} components mapped")
    print(f"  workbook_meta  : version={meta.get('Workbook Version', '(none)')}")
    for k, v in boms.items():
        print(f"  BOM {k}: {len(v['rows'])} rows, "
              f"{len(v['components'])} components, "
              f"struct={v['structural']!r}, "
              f"config_selectable={v['config_selectable']}")


if __name__ == "__main__":
    main()
