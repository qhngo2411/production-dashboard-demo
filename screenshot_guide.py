"""Capture tightly-framed screenshots of ProductionBOM.html for the Wiki tab.

Strategy: drive the dashboard, then for each shot capture *only the relevant
panel element* (selenium's element.screenshot()) so the wiki figures aren't
loose page-level captures. For each shot we also record the bounding boxes
of the inner elements we want to annotate, in image-pixel coordinates, and
write them to a sidecar `assets/guide/annotations.json` that build.py
inlines into the template. The wiki SVG overlay reads those coords and
renders dashed callouts at exactly the right place.

Outputs:
  assets/guide/bom-builder.png
  assets/guide/materials-browse.png
  assets/guide/materials-admin.png
  assets/guide/annotations.json

Requires Chrome + selenium.
"""
import json
import pathlib
import time

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

ROOT = pathlib.Path(__file__).resolve().parent
OUT_DIR = ROOT / "assets" / "guide"
OUT_DIR.mkdir(parents=True, exist_ok=True)
ANNOTATIONS_JSON = OUT_DIR / "annotations.json"

DPR = 1.5  # device-pixel-ratio used at capture time; selenium element
          # screenshots return *image* pixels, so rect coords from
          # getBoundingClientRect (CSS pixels) need to scale by DPR.

opts = Options()
opts.add_argument("--headless=new")
opts.add_argument("--window-size=1480,1100")
opts.add_argument("--hide-scrollbars")
opts.add_argument(f"--force-device-scale-factor={DPR}")

driver = webdriver.Chrome(options=opts)
driver.get((ROOT / "ProductionBOM.html").as_uri())
time.sleep(0.6)


def select(select_id: str, value: str):
    driver.execute_script(
        """
        const sel = document.getElementById(arguments[0]);
        if (!sel) return;
        const opt = Array.from(sel.options).find(
            o => o.value === arguments[1] || o.text === arguments[1]
        );
        if (opt) {
            sel.value = opt.value;
            sel.dispatchEvent(new Event('change', {bubbles: true}));
            sel.dispatchEvent(new Event('input', {bubbles: true}));
        }
        """,
        select_id, value,
    )
    time.sleep(0.15)


def relative_box(parent, child_selector: str):
    """Return {x,y,w,h} of `child_selector` relative to `parent`, scaled to
    image pixels (multiplied by DPR). Selenium's element.screenshot() yields
    an image whose top-left is the parent's top-left in CSS pixels — so we
    just subtract parent rect from child rect, then scale."""
    return driver.execute_script(
        """
        const parent = arguments[0], sel = arguments[1], dpr = arguments[2];
        const child = parent.querySelector(sel);
        if (!child) return null;
        const p = parent.getBoundingClientRect();
        const c = child.getBoundingClientRect();
        return {
            x: Math.round((c.left - p.left) * dpr),
            y: Math.round((c.top  - p.top ) * dpr),
            w: Math.round(c.width  * dpr),
            h: Math.round(c.height * dpr),
        };
        """,
        parent, child_selector, DPR,
    )


def capture_panel(view_name: str, out_filename: str, annotations):
    panel = driver.find_element(By.CSS_SELECTOR, f"#view-{view_name} .panel")
    # Scroll to top so the captured panel starts at row 0.
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(0.15)
    out_path = OUT_DIR / out_filename
    panel.screenshot(str(out_path))
    print(f"  wrote {out_path.relative_to(ROOT)}  ({out_path.stat().st_size:,} bytes)")
    return panel


all_annotations: dict = {}


# 1. BOM Builder ----------------------------------------------------------
print("[1/3] BOM Builder…")
select("bomType", "Workbench")
select("finish", "Slate Grey")
select("finishType", "Powder Coat")
select("productSize", '36" x 48"')
select("config", "Reinforced")
select("mounting", "floor")
select("hardwareTier", "premium")
driver.execute_script("const i=document.getElementById('orderQty'); i.value=4; i.dispatchEvent(new Event('input',{bubbles:true}));")
time.sleep(0.3)

panel = capture_panel("builder", "bom-builder.png", all_annotations)
controls = relative_box(panel, ".controls")
caption  = relative_box(panel, "#bomCaption")
table    = relative_box(panel, "table.bom")
summary  = relative_box(panel, "#bomSummary")
all_annotations["bom-builder.png"] = [
    {**controls, "label": "1. Configure: every input cascades into the BOM"},
    {**caption,  "label": "2. Active selection summary with color swatch"},
    {**table,    "label": "3. Live BOM — item codes, mount, lead time, subtotal"},
    {**summary,  "label": "4. Grand total + max lead time"},
]

# 2. Materials Lookup, browse mode ---------------------------------------
print("[2/3] Materials Lookup (browse)…")
driver.find_element(By.CSS_SELECTOR, '.view-toggle button[data-view="materials"]').click()
time.sleep(0.4)
driver.execute_script(
    "document.querySelectorAll('details.fold[data-fold]').forEach((d,i)=>{ d.open = (i===0); });"
)
time.sleep(0.25)

panel = capture_panel("materials", "materials-browse.png", all_annotations)
toolbar = relative_box(panel, ".materials-toolbar")
finishes_table = relative_box(panel, "#finishesTable")
all_annotations["materials-browse.png"] = [
    {**toolbar,        "label": "1. Live search + Expand-all / Collapse-all"},
    {**finishes_table, "label": "2. Color-swatched finish rows with per-finish-type SKUs"},
]

# 3. Materials Lookup with Admin Mode on ---------------------------------
print("[3/3] Materials Lookup + Admin Mode…")
driver.find_element(By.ID, "adminToggleBtn").click()
time.sleep(0.3)
driver.execute_script(
    "document.querySelectorAll('details.fold[data-fold]').forEach(d=>{d.open=true});"
)
# Mark the first SKU cell dirty to demonstrate the unsaved-edit highlight.
driver.execute_script("""
  const td = document.querySelector('#finishesTable tbody td.editable');
  if (td) {
    td.classList.add('dirty');
    td.textContent = 'PC-SG-001-A';
  }
  document.getElementById('unsavedBadge').classList.remove('hidden');
  document.getElementById('unsavedBadge').textContent = '1 unsaved edit';
""")
time.sleep(0.25)

panel = capture_panel("materials", "materials-admin.png", all_annotations)
admin_bar = relative_box(panel, "#adminBar")
dirty_cell = relative_box(panel, "#finishesTable td.dirty")
all_annotations["materials-admin.png"] = [
    {**admin_bar,  "label": "1. Admin bar: Save & Download / Export .xlsx / Discard"},
    {**dirty_cell, "label": "2. Unsaved edits highlight in amber"},
]

driver.quit()

ANNOTATIONS_JSON.write_text(
    json.dumps(all_annotations, indent=2, ensure_ascii=False),
    encoding="utf-8",
)
print(f"Wrote {ANNOTATIONS_JSON.relative_to(ROOT)}")
print("done.")
