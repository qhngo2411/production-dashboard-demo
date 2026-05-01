"""Quick QA of the generated ProductionBOM.html.

Renders the file in headless Chrome, switches to the Wiki tab, and saves a
full-page PNG so you can eyeball the embedded screenshots and annotation
overlays. Useful when iterating on screenshot_guide.py — no need to open
the file by hand.
"""
import pathlib
import time

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

ROOT = pathlib.Path(__file__).resolve().parent
OUT  = ROOT / "assets" / "guide" / "wiki-verify.png"

opts = Options()
opts.add_argument("--headless=new")
opts.add_argument("--window-size=1480,2400")
opts.add_argument("--hide-scrollbars")

driver = webdriver.Chrome(options=opts)
driver.get((ROOT / "ProductionBOM.html").as_uri())
time.sleep(0.6)

driver.find_element(By.CSS_SELECTOR, '.view-toggle button[data-view="wiki"]').click()
time.sleep(0.5)
driver.execute_script(
    "document.querySelectorAll('details.fold').forEach(d=>{d.open=true});"
)
time.sleep(0.3)

# Resize body to its full scrollHeight so save_screenshot captures everything
h = driver.execute_script("return document.body.scrollHeight;")
driver.set_window_size(1480, max(h + 100, 1100))
time.sleep(0.3)

driver.save_screenshot(str(OUT))
print(f"Wrote {OUT.relative_to(ROOT)}  ({OUT.stat().st_size:,} bytes)")
driver.quit()
