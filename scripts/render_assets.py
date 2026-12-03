import argparse
import json
import os
import re
from playwright.sync_api import sync_playwright

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CATALOG_PATH = os.path.join(REPO_ROOT, "assets", "catalog.json")
DEFAULT_OUT_DIR = os.path.join(REPO_ROOT, "assets", "rendered_cache")


def wrap_as_diecut_sticker(svg_text, size=140):
    """Wrap any SVG inside a Canva-style cream (#FCF6EA) die-cut border + #231F20 ink outline + hard shadow."""
    vb_match = re.search(r'viewBox="([^"]+)"', svg_text)
    vb = vb_match.group(1) if vb_match else "0 0 72 72"
    inner = re.sub(r'^.*?<svg[^>]*>', '', svg_text, flags=re.DOTALL)
    inner = re.sub(r'</svg>\s*$', '', inner, flags=re.DOTALL)
    pad = int(size * 0.14)
    inner_size = size - 2 * pad

    return f"""<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" viewBox="0 0 {size} {size}">
      <defs>
        <filter id="stickerFilter" x="-30%" y="-30%" width="160%" height="160%">
          <feMorphology in="SourceAlpha" result="D_INK" operator="dilate" radius="2.6"/>
          <feFlood flood-color="#231F20" result="C_INK"/>
          <feComposite in="C_INK" in2="D_INK" operator="in" result="INK_BORDER"/>
          <feOffset in="INK_BORDER" dx="2.4" dy="2.4" result="SHADOW"/>
          <feMorphology in="SourceAlpha" result="D_CREAM" operator="dilate" radius="1.9"/>
          <feFlood flood-color="#FCF6EA" result="C_CREAM"/>
          <feComposite in="C_CREAM" in2="D_CREAM" operator="in" result="CREAM_RING"/>
          <feMerge>
            <feMergeNode in="SHADOW"/>
            <feMergeNode in="INK_BORDER"/>
            <feMergeNode in="CREAM_RING"/>
            <feMergeNode in="SourceGraphic"/>
          </feMerge>
        </filter>
      </defs>
      <g filter="url(#stickerFilter)">
        <svg x="{pad}" y="{pad}" width="{inner_size}" height="{inner_size}" viewBox="{vb}">
          {inner}
        </svg>
      </g>
    </svg>"""


def parse_svg_dimensions(svg_text, default_w=240, default_h=240):
    wm = re.search(r'<svg[^>]*\bwidth="([0-9.]+)', svg_text)
    hm = re.search(r'<svg[^>]*\bheight="([0-9.]+)', svg_text)
    if wm and hm:
        return max(40, int(float(wm.group(1)))), max(40, int(float(hm.group(1))))
    vb = re.search(r'viewBox="[0-9.\s]+\s+([0-9.]+)\s+([0-9.]+)"', svg_text)
    if vb:
        return max(40, int(float(vb.group(1)))), max(40, int(float(vb.group(2))))
    return default_w, default_h


def render_svg_batch(svg_specs, out_dir, sticker=False, scale=2):
    """svg_specs: list of (out_filename, svg_path). Returns list of output PNG paths."""
    os.makedirs(out_dir, exist_ok=True)
    rendered = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        for out_name, svg_path in svg_specs:
            with open(svg_path, "r", encoding="utf-8") as f:
                svg_text = f.read()
            if sticker:
                w, h = 140, 140
                svg_html = wrap_as_diecut_sticker(svg_text, size=140)
            else:
                w, h = parse_svg_dimensions(svg_text, 220, 220)
                if w < 120 and h < 120:
                    w, h = w * 2, h * 2
                svg_html = svg_text

            page = browser.new_page(viewport={"width": w, "height": h}, device_scale_factor=scale)
            page.set_content(f"<html><body style='margin:0;padding:0;background:transparent;'>{svg_html}</body></html>")
            out_path = os.path.join(out_dir, out_name)
            page.screenshot(path=out_path, omit_background=True)
            page.close()
            rendered.append(out_path)
        browser.close()
    return rendered


def main():
    parser = argparse.ArgumentParser(description="Render catalog SVG assets into transparent PNGs or die-cut stickers.")
    parser.add_argument("--ids", nargs="+", required=True, help="Asset IDs from assets/catalog.json (e.g., rc_char_boy_waving om_1f392)")
    parser.add_argument("--out-dir", default=DEFAULT_OUT_DIR, help="Output directory for PNGs")
    parser.add_argument("--sticker", action="store_true", help="Apply cream die-cut rim + black ink border + hard shadow")
    parser.add_argument("--scale", type=int, default=2, help="Device pixel ratio (default: 2)")
    args = parser.parse_args()

    with open(CATALOG_PATH, "r", encoding="utf-8") as f:
        catalog = {x["id"]: x for x in json.load(f)}

    specs = []
    for aid in args.ids:
        if aid not in catalog:
            raise SystemExit(f"Asset ID not found in catalog.json: {aid}")
        rel = catalog[aid]["path"]
        specs.append((f"{aid}.png", os.path.join(REPO_ROOT, rel)))

    paths = render_svg_batch(specs, args.out_dir, sticker=args.sticker, scale=args.scale)
    for p in paths:
        print("Rendered:", p)


if __name__ == "__main__":
    main()
