"""Extract the mock workbook into data.json for the dashboard.

Reads assets/source/mock_workbook.xlsx and emits a JSON document with:
  - bom_types     : list of product line names
  - finishes      : { finish_name: { powder_coat_sku, anodized_sku, ... } }
  - edge_bands    : { "standard"/"reinforced": { finish_name: sku } }
  - boms          : { product_line: { config_selectable, components, rows } }
  - workbook_meta : flat dict from the _Meta sheet (version, date, editor, ...)

The schema mirrors what template.html expects, so build.py can drop the
result straight in via the /*__DATA__*/ sentinel.
"""
import json
import math
import pathlib

import openpyxl

ROOT = pathlib.Path(__file__).resolve().parent
SRC = ROOT / "assets" / "source" / "mock_workbook.xlsx"
OUT = ROOT / "data.json"

# Sheets that are NOT product-line BOMs; everything else is treated as a BOM.
RESERVED_SHEETS = {"_Meta", "Finishes", "EdgeBands"}


def cell(v):
    """Normalize an openpyxl cell value: blanks and NaN → None, strip strings."""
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
    """Finishes sheet → { name: { powder_coat_sku, anodized_sku, stainless_sku,
                                  primary_hardware, secondary_hardware } }"""
    ws = wb["Finishes"]
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = cell(row[0]) if row else None
        if not name:
            continue
        vals = list(row) + [None] * (6 - len(row))
        out[name] = {
            "powder_coat_sku":  cell(vals[1]),
            "anodized_sku":     cell(vals[2]),
            "stainless_sku":    cell(vals[3]),
            "primary_hardware": cell(vals[4]),
            "secondary_hardware": cell(vals[5]),
        }
    return out


def read_edge_bands(wb) -> dict:
    """EdgeBands sheet → { 'standard': {finish: sku}, 'reinforced': {finish: sku} }"""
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


def parse_bom_sheet(ws) -> dict:
    """A BOM sheet has:
       Row 1: column headers ('Size', maybe 'Configuration', then component names)
       Row 2: units (one per component column)
       Row 3: item codes (one per component column)
       Row 4+: data rows.
    Column A is always Size; column B is Configuration if config_selectable.
    """
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 4:
        return {"config_selectable": False, "components": [], "rows": []}

    headers = [cell(x) for x in rows[0]]
    units   = [cell(x) for x in rows[1]]
    items   = [cell(x) for x in rows[2]]

    # Detect Configuration column: column B is "Configuration" or its data
    # rows contain Standard/Reinforced.
    config_selectable = (
        len(headers) > 1 and (headers[1] or "").lower() == "configuration"
    )
    if not config_selectable:
        # Sniff data: maybe the header was missed but values are there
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
    meta       = read_meta(wb)

    bom_sheets = [s for s in wb.sheetnames if s not in RESERVED_SHEETS]
    boms = {name: parse_bom_sheet(wb[name]) for name in bom_sheets}

    wb.close()

    data = {
        "bom_types":     bom_sheets,
        "finishes":      finishes,
        "edge_bands":    edge_bands,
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
    print(f"  workbook_meta  : version={meta.get('Workbook Version', '(none)')}")
    for k, v in boms.items():
        print(f"  BOM {k}: {len(v['rows'])} rows, "
              f"{len(v['components'])} components, "
              f"config_selectable={v['config_selectable']}")


if __name__ == "__main__":
    main()
