"""Generate LinkedIn-ready promo assets for ProductionBOM.html.

Produces, into assets/source/:
  linkedin-thumbnail.png   — clean dashboard with a populated BOM (the hero shot)
  linkedin-admin.png       — Admin Mode shot (shows depth beyond the main view)
  linkedin-demo.mp4        — short screencast of the pick-flow (~22s, 10 fps)
  LINKS.md                 — repo URL + suggested LinkedIn caption

Requires Chrome + selenium + imageio + imageio-ffmpeg.
"""
import io
import pathlib
import time

import imageio.v2 as imageio
import numpy as np
from PIL import Image
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

ROOT    = pathlib.Path(__file__).resolve().parent
OUT_DIR = ROOT / "assets" / "source"
OUT_DIR.mkdir(parents=True, exist_ok=True)

REPO_URL = "https://github.com/qhngo2411/production-dashboard-demo"

WIDTH, HEIGHT = 1400, 900
DPR = 1.0   # keep 1.0 for sane MP4 file sizes
FPS = 10

opts = Options()
opts.add_argument("--headless=new")
opts.add_argument(f"--window-size={WIDTH},{HEIGHT}")
opts.add_argument("--hide-scrollbars")
opts.add_argument(f"--force-device-scale-factor={DPR}")

driver = webdriver.Chrome(options=opts)
driver.get((ROOT / "ProductionBOM.html").as_uri())
time.sleep(0.8)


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


def set_value(elem_id: str, value):
    driver.execute_script(
        "const el=document.getElementById(arguments[0]);"
        "el.value=arguments[1];"
        "el.dispatchEvent(new Event('input',{bubbles:true}));"
        "el.dispatchEvent(new Event('change',{bubbles:true}));",
        elem_id, value,
    )


def click_view(view: str):
    driver.find_element(By.CSS_SELECTOR, f'.view-toggle button[data-view="{view}"]').click()


def screenshot_array() -> np.ndarray:
    png = driver.get_screenshot_as_png()
    return np.array(Image.open(io.BytesIO(png)).convert("RGB"))


# ---------------------------------------------------------------------------
# 1. Thumbnail — populated BOM Builder
# ---------------------------------------------------------------------------
print("[1/4] linkedin-thumbnail.png …")
click_view("builder")
select("bomType", "Tool Cabinet")
select("finish", "Cobalt Blue")
select("finishType", "Anodized")
select("productSize", '48" x 60"')
select("config", "Reinforced")
select("mounting", "mobile")
select("hardwareTier", "premium")
set_value("orderQty", 6)
time.sleep(0.5)
driver.execute_script("window.scrollTo(0, 0);")
time.sleep(0.2)
out_thumb = OUT_DIR / "linkedin-thumbnail.png"
driver.save_screenshot(str(out_thumb))
print(f"  wrote {out_thumb.relative_to(ROOT)}  ({out_thumb.stat().st_size:,} bytes)")

# ---------------------------------------------------------------------------
# 2. Admin Mode shot
# ---------------------------------------------------------------------------
print("[2/4] linkedin-admin.png …")
click_view("materials")
time.sleep(0.4)
driver.find_element(By.ID, "adminToggleBtn").click()
time.sleep(0.3)
driver.execute_script(
    "document.querySelectorAll('details.fold[data-fold]').forEach(d=>{d.open=true});"
)
# Mark a SKU dirty for visual interest
driver.execute_script("""
  const td = document.querySelector('#finishesTable tbody td.editable');
  if (td) {
    td.classList.add('dirty');
    td.textContent = 'PC-SG-001-A';
  }
  const b = document.getElementById('unsavedBadge');
  b.classList.remove('hidden');
  b.textContent = '1 unsaved edit';
""")
time.sleep(0.2)
driver.execute_script("window.scrollTo(0, 0);")
time.sleep(0.2)
out_admin = OUT_DIR / "linkedin-admin.png"
driver.save_screenshot(str(out_admin))
print(f"  wrote {out_admin.relative_to(ROOT)}  ({out_admin.stat().st_size:,} bytes)")

# ---------------------------------------------------------------------------
# 3. Screen recording (MP4) of the pick flow
# ---------------------------------------------------------------------------
# Reset to a clean BOM Builder state and walk through the cascading inputs
# at a comfortable pace, capturing frames between every step. Each step
# captures HOLD frames so the viewer can read what changed.
print("[3/4] linkedin-demo.mp4 …")

# Clean up admin state from step 2
driver.execute_script("""
  const td = document.querySelector('#finishesTable tbody td.dirty');
  if (td) { td.classList.remove('dirty'); td.textContent = 'PC-SG-001'; }
  document.getElementById('unsavedBadge').classList.add('hidden');
""")
driver.find_element(By.ID, "adminToggleBtn").click()  # exit admin
time.sleep(0.2)
click_view("builder")
select("bomType", "Workbench")
select("finish", "Slate Grey")
select("finishType", "Powder Coat")
select("productSize", '24" x 36"')
select("config", "Standard")
select("mounting", "floor")
select("hardwareTier", "standard")
set_value("orderQty", 1)
time.sleep(0.5)

frames: list[np.ndarray] = []
HOLD = 14         # ~1.4s at 10 fps — long enough to read

def hold(n=HOLD):
    for _ in range(n):
        frames.append(screenshot_array())

def announce(label: str):
    print(f"    {label}")

announce("opening")
hold(18)
announce("Product Line -> Tool Cabinet")
select("bomType", "Tool Cabinet")
hold()
announce("Finish -> Cobalt Blue")
select("finish", "Cobalt Blue")
hold()
announce("Finish Type -> Anodized")
select("finishType", "Anodized")
hold()
announce("Size -> 48\" x 60\"")
select("productSize", '48" x 60"')
hold()
announce("Configuration -> Reinforced")
select("config", "Reinforced")
hold()
announce("Mounting -> Mobile (casters appear)")
select("mounting", "mobile")
hold()
announce("Hardware Tier -> Premium")
select("hardwareTier", "premium")
hold()
announce("Order Quantity -> 6 (subtotals 6×)")
set_value("orderQty", 6)
hold(18)

# Quick visit to Materials Lookup with a search filter
announce("Materials Lookup -> search 'stainless'")
click_view("materials")
hold(8)
driver.execute_script(
    "const i=document.getElementById('materialSearch');"
    "i.value='stainless';"
    "i.dispatchEvent(new Event('input',{bubbles:true}));"
)
hold(20)

driver.quit()

print(f"    captured {len(frames)} frames ({len(frames)/FPS:.1f}s @ {FPS} fps)")

# Encode MP4 — yuv420p + libx264, web-friendly.
out_mp4 = OUT_DIR / "linkedin-demo.mp4"
writer = imageio.get_writer(
    str(out_mp4),
    fps=FPS,
    codec="libx264",
    quality=8,
    macro_block_size=1,           # avoid the size-must-be-divisible warning
    ffmpeg_params=["-pix_fmt", "yuv420p", "-movflags", "+faststart"],
)
for fr in frames:
    writer.append_data(fr)
writer.close()
print(f"  wrote {out_mp4.relative_to(ROOT)}  ({out_mp4.stat().st_size:,} bytes)")

# ---------------------------------------------------------------------------
# 4. LINKS.md
# ---------------------------------------------------------------------------
print("[4/4] LINKS.md …")
links = OUT_DIR / "LINKS.md"
links.write_text(f"""# Production BOM Dashboard — LinkedIn assets

**Repo:** {REPO_URL}

**Open the live demo:** clone the repo and double-click `ProductionBOM.html`,
or download just that one file from the repo. No install, no internet.

## Files in this folder
- `linkedin-thumbnail.png` — populated BOM Builder shot, use as the post thumbnail.
- `linkedin-admin.png` — Admin Mode shot, shows the editing flow.
- `linkedin-demo.mp4` — ~22s screencast of the pick flow.
- `mock_workbook.xlsx` — the source-of-truth Excel the dashboard is built from
  (build-pipeline input, included for completeness).

## Suggested LinkedIn caption

> A small portfolio piece: a single-file, offline-first Bill of Materials
> dashboard for a fictional manufacturing shop. One HTML file (~1.5 MB) bundles
> the data, fonts, logo, and screenshots — drop it on a shared drive or USB
> stick and it just works. Pick a product line, finish, mounting type — every
> input visibly cascades through item codes, lead time, and price. Admin Mode
> lets non-engineers edit SKUs in the browser and re-emit the file with the
> edits baked in.
>
> Same architecture as the real internal tool I built; different domain.
>
> Code + walkthrough: {REPO_URL}
""", encoding="utf-8")
print(f"  wrote {links.relative_to(ROOT)}")
print("done.")
