"""Combine template.html + data.json + offline assets into ProductionBOM.html.

Sentinels in template.html:
  /*__DATA__*/                — replaced with data.json contents (a JSON literal)
  /*__FONTS_CSS__*/           — replaced with offline @font-face CSS
  /*__GUIDE_ANNOTATIONS__*/   — replaced with assets/guide/annotations.json
                                (or {} if the screenshot pass hasn't run yet)
  __LOGO_DATA_URI__           — replaced with data: URI for the logo
  __GUIDE_IMG_*__             — replaced with data: URIs for wiki screenshots

The /*__DATA_START__*/ and /*__DATA_END__*/ sibling markers inside the
template wrap the JSON so the in-app "Save & Download" feature can splice
edited data back into a fresh copy of the HTML.
"""
import base64
import json
import pathlib
import sys

ROOT = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

try:
    from assets import LOGO_DATA_URI, FONTS_CSS  # type: ignore
except ImportError:
    raise SystemExit("assets.py not found. Run `python fetch_assets.py` first.")

GUIDE_IMGS = {
    "__GUIDE_IMG_BOM_BUILDER__":     "assets/guide/bom-builder.png",
    "__GUIDE_IMG_MATERIALS_BROWSE__": "assets/guide/materials-browse.png",
    "__GUIDE_IMG_MATERIALS_ADMIN__":  "assets/guide/materials-admin.png",
}
ANNOTATIONS_JSON = ROOT / "assets" / "guide" / "annotations.json"

# Sanity-check sentinels and load inputs.
data = json.loads((ROOT / "data.json").read_text(encoding="utf-8"))
data_json = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
tpl = (ROOT / "template.html").read_text(encoding="utf-8")
for sentinel in (
    "/*__DATA__*/", "/*__FONTS_CSS__*/", "/*__GUIDE_ANNOTATIONS__*/",
    "__LOGO_DATA_URI__",
):
    if sentinel not in tpl:
        raise SystemExit(f"Template missing sentinel: {sentinel}")

if ANNOTATIONS_JSON.exists():
    annotations = json.loads(ANNOTATIONS_JSON.read_text(encoding="utf-8"))
else:
    print("  (no annotations.json yet — wiki figures will render without overlays)")
    annotations = {}
annotations_str = json.dumps(annotations, ensure_ascii=False).replace("</", "<\\/")

out = (tpl
       .replace("/*__DATA__*/", data_json)
       .replace("/*__FONTS_CSS__*/", FONTS_CSS)
       .replace("/*__GUIDE_ANNOTATIONS__*/", annotations_str)
       .replace("__LOGO_DATA_URI__", LOGO_DATA_URI))

# Wiki screenshots are optional — if missing, leave a placeholder so the
# pipeline still runs end-to-end before the user has Chrome / selenium set up.
PLACEHOLDER_PNG = base64.b64encode(bytes.fromhex(
    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4"
    "890000000d49444154789c63f8cf800100000300010056ca5e3a0000000049"
    "454e44ae426082"
)).decode("ascii")

for sentinel, rel in GUIDE_IMGS.items():
    if sentinel not in out:
        continue
    img = ROOT / rel
    if img.exists():
        b64 = base64.b64encode(img.read_bytes()).decode("ascii")
    else:
        print(f"  (placeholder for {rel} — run screenshot_guide.py to embed real screenshots)")
        b64 = PLACEHOLDER_PNG
    out = out.replace(sentinel, f"data:image/png;base64,{b64}")

(ROOT / "ProductionBOM.html").write_text(out, encoding="utf-8")
print(f"Wrote ProductionBOM.html  ({len(out):,} bytes)")
