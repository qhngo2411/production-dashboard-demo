"""Capture screenshots of ProductionBOM.html for embedding in the Wiki tab.

Outputs three PNGs into assets/guide/. Build.py picks them up on the next
run and inlines them as data: URIs.

Requires Chrome + selenium (`pip install selenium`). If selenium can't find
a chromedriver, install one (`pip install webdriver-manager` or use Chrome's
built-in driver path).
"""
import pathlib
import time

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

ROOT = pathlib.Path(__file__).resolve().parent
OUT_DIR = ROOT / "assets" / "guide"
OUT_DIR.mkdir(parents=True, exist_ok=True)

opts = Options()
opts.add_argument("--headless=new")
opts.add_argument("--window-size=1480,1100")
opts.add_argument("--hide-scrollbars")
opts.add_argument("--force-device-scale-factor=1.5")

driver = webdriver.Chrome(options=opts)
driver.get((ROOT / "ProductionBOM.html").as_uri())
time.sleep(0.6)


def shot(filename: str):
    path = OUT_DIR / filename
    driver.save_screenshot(str(path))
    print(f"  wrote {path.relative_to(ROOT)}  ({path.stat().st_size:,} bytes)")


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
        }
        """,
        select_id, value,
    )
    time.sleep(0.15)


# 1. BOM Builder with a representative configuration
print("[1/3] BOM Builder…")
select("bomType", "Workbench")
select("finish", "Slate Grey")
select("productSize", '36" x 48"')
select("config", "Reinforced")
time.sleep(0.3)
shot("bom-builder.png")

# 2. Materials Lookup, browse mode
print("[2/3] Materials Lookup (browse)…")
driver.find_element(By.CSS_SELECTOR, '.view-toggle button[data-view="materials"]').click()
time.sleep(0.4)
driver.execute_script(
    "document.querySelectorAll('details.fold').forEach((d,i)=>{ d.open = (i===0); });"
)
time.sleep(0.3)
shot("materials-browse.png")

# 3. Materials Lookup with Admin Mode on
print("[3/3] Materials Lookup + Admin Mode…")
driver.find_element(By.ID, "adminToggleBtn").click()
time.sleep(0.4)
driver.execute_script(
    "document.querySelectorAll('details.fold').forEach(d=>{d.open=true});"
)
time.sleep(0.3)
shot("materials-admin.png")

driver.quit()
print("done.")
