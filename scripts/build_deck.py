import argparse
import json
import os
from PIL import Image, ImageDraw, ImageEnhance, ImageOps
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK
from themes import THEMES, get_theme

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CATALOG_PATH = os.path.join(REPO_ROOT, "assets", "catalog.json")
CORE_PNG_DIR = os.path.join(REPO_ROOT, "assets", "pre-rendered-core")
CACHE_PNG_DIR = os.path.join(REPO_ROOT, "assets", "rendered_cache")

COLORS = THEMES["retro-classroom"]["colors"]


def resolve_color(val, palette=None):
    pal = palette or COLORS
    if isinstance(val, str):
        if val in pal:
            val = pal[val]
        elif val.startswith("#") and len(val) == 7:
            val = (int(val[1:3], 16), int(val[3:5], 16), int(val[5:7], 16))
        else:
            val = pal["CREAM"]
    return RGBColor(val[0], val[1], val[2])


def resolve_color_tuple(val, palette=None):
    pal = palette or COLORS
    if isinstance(val, str):
        if val in pal:
            return pal[val]
        if val.startswith("#") and len(val) == 7:
            return (int(val[1:3], 16), int(val[3:5], 16), int(val[5:7], 16))
    return tuple(val)


def make_polaroid(raw_path, out_path, w_in, h_in, show_tape=True, palette=None):
    pal = palette or COLORS
    dpi = 180
    tot_w = max(220, int(round(w_in * dpi)))
    tot_h = max(180, int(round(h_in * dpi)))
    sh_off = max(6, int(min(tot_w, tot_h) * 0.024))
    tape_extra_top = int(tot_h * 0.06) if show_tape else 0

    card_w = tot_w - sh_off
    card_h = tot_h - sh_off - tape_extra_top
    card_x, card_y = 0, tape_extra_top
    pad_x = max(12, int(card_w * 0.055))
    pad_top = max(12, int(card_h * 0.055))
    pad_bot = max(20, int(card_h * 0.11))
    ph_w = max(60, card_w - 2 * pad_x)
    ph_h = max(60, card_h - pad_top - pad_bot)

    im = Image.open(raw_path).convert("RGB")
    im = ImageOps.fit(im, (ph_w, ph_h), method=Image.Resampling.LANCZOS, centering=(0.5, 0.30))
    im = ImageEnhance.Brightness(im).enhance(1.07)
    im = ImageEnhance.Color(im).enhance(0.96)
    im = ImageEnhance.Contrast(im).enhance(0.95)
    im = Image.blend(im, Image.new("RGB", (ph_w, ph_h), (252, 240, 218)), 0.09)

    canvas = Image.new("RGBA", (tot_w, tot_h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(canvas)
    draw.rectangle([card_x + sh_off, card_y + sh_off, card_x + card_w + sh_off - 1, card_y + card_h + sh_off - 1], fill=pal["SHADOW"] + (255,))
    bd_w = max(2, int(min(tot_w, tot_h) * 0.008))
    draw.rectangle([card_x, card_y, card_x + card_w - 1, card_y + card_h - 1], fill=pal["CREAM"] + (255,), outline=pal["INK"] + (255,), width=bd_w)
    px_x, px_y = card_x + pad_x, card_y + pad_top
    canvas.paste(im.convert("RGBA"), (px_x, px_y))
    draw.rectangle([px_x, px_y, px_x + ph_w - 1, px_y + ph_h - 1], outline=pal["INK"] + (255,), width=max(2, bd_w - 1))

    if show_tape:
        tw = max(54, int(card_w * 0.28))
        th = max(18, int(tot_h * 0.085))
        tape = Image.new("RGBA", (tw + 12, th + 12), (0, 0, 0, 0))
        td = ImageDraw.Draw(tape)
        td.rectangle([6, 6, 6 + tw, 6 + th], fill=pal["RIBBON_ORANGE"] + (238,), outline=pal["INK"] + (255,), width=max(2, bd_w - 1))
        tape_rot = tape.rotate(-3.5, expand=True, resample=Image.Resampling.BICUBIC)
        tx = card_x + (card_w - tape_rot.width) // 2
        ty = max(0, card_y - tape_rot.height // 2 + 2)
        canvas.alpha_composite(tape_rot, (tx, ty))

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    canvas.save(out_path, "PNG")
    return out_path


def set_morph_transition(slide, dur_ms=1150, adv_click=True, adv_tm_ms=None):
    NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
    NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

    sld_el = slide._element
    for tag in (f"{{{NS_P}}}transition", f"{{{NS_MC}}}AlternateContent"):
        for existing in sld_el.findall(tag):
            sld_el.remove(existing)

    alt = etree.Element(f"{{{NS_MC}}}AlternateContent", nsmap={"mc": NS_MC})
    choice = etree.SubElement(alt, f"{{{NS_MC}}}Choice", Requires="p159")
    trans_c = etree.SubElement(choice, f"{{{NS_P}}}transition", nsmap={"p": NS_P, "p14": NS_P14})
    trans_c.set("spd", "med")
    trans_c.set("advClick", "1" if adv_click else "0")
    if adv_tm_ms is not None:
        trans_c.set("advTm", str(adv_tm_ms))
    trans_c.set(f"{{{NS_P14}}}dur", str(dur_ms))
    morph = etree.SubElement(trans_c, f"{{{NS_P159}}}morph", nsmap={"p159": NS_P159})
    morph.set("option", "byObject")

    fb = etree.SubElement(alt, f"{{{NS_MC}}}Fallback")
    trans_fb = etree.SubElement(fb, f"{{{NS_P}}}transition", nsmap={"p": NS_P})
    trans_fb.set("spd", "med")
    trans_fb.set("advClick", "1" if adv_click else "0")
    if adv_tm_ms is not None:
        trans_fb.set("advTm", str(adv_tm_ms))
    etree.SubElement(trans_fb, f"{{{NS_P}}}fade")

    clr_ovr = sld_el.find(f"{{{NS_P}}}clrMapOvr")
    (clr_ovr if clr_ovr is not None else sld_el.find(f"{{{NS_P}}}cSld")).addnext(alt)


def resolve_asset_png(asset_ref, catalog_map):
    # Direct relative path or pre-rendered core file
    if asset_ref.lower().endswith(".png"):
        for base in (REPO_ROOT, CORE_PNG_DIR, CACHE_PNG_DIR):
            cand = os.path.join(base, asset_ref)
            if os.path.exists(cand):
                return cand
    # Asset ID in catalog -> check pre-rendered core or render_cache, or render via Playwright
    core_cand = os.path.join(CORE_PNG_DIR, f"{asset_ref}.png")
    if os.path.exists(core_cand):
        return core_cand
    cache_cand = os.path.join(CACHE_PNG_DIR, f"{asset_ref}.png")
    if os.path.exists(cache_cand):
        return cache_cand
    if asset_ref in catalog_map:
        from render_assets import render_svg_batch
        svg_path = os.path.join(REPO_ROOT, catalog_map[asset_ref]["path"])
        is_stk = catalog_map[asset_ref]["style"] == "openmoji-flat-ink"
        return render_svg_batch([(f"{asset_ref}.png", svg_path)], CACHE_PNG_DIR, sticker=is_stk)[0]
    raise FileNotFoundError(f"Asset reference not found: {asset_ref}")


def add_themed_box(slide, name, x, y, w, h, fill_val, theme, rot=0.0, border_val="INK", border_pt=None, shadow_off=0.06):
    pal = theme["colors"]
    shp_type = MSO_SHAPE.ROUNDED_RECTANGLE if theme["shape"] == "rounded" else MSO_SHAPE.RECTANGLE
    if theme.get("hard_shadow", True):
        sh = slide.shapes.add_shape(shp_type, Inches(x + shadow_off), Inches(y + shadow_off), Inches(w), Inches(h))
        sh.name = f"{name}_sh"
        if abs(rot) > 0.01:
            sh.rotation = rot
        if shp_type == MSO_SHAPE.ROUNDED_RECTANGLE:
            sh.adjustments[0] = 0.06
        sh.shadow.inherit = False
        sh.fill.solid()
        sh.fill.fore_color.rgb = resolve_color("SHADOW", pal)
        sh.line.fill.background()

    box = slide.shapes.add_shape(shp_type, Inches(x), Inches(y), Inches(w), Inches(h))
    box.name = name
    if abs(rot) > 0.01:
        box.rotation = rot
    if shp_type == MSO_SHAPE.ROUNDED_RECTANGLE:
        box.adjustments[0] = 0.06
    box.shadow.inherit = False
    box.fill.solid()
    box.fill.fore_color.rgb = resolve_color(fill_val, pal)
    box.line.color.rgb = resolve_color(border_val, pal)
    box.line.width = Pt(border_pt if border_pt is not None else theme["border_pt"])
    return box


def build_from_spec(spec_path, out_pptx, theme_name=None):
    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)
    with open(CATALOG_PATH, "r", encoding="utf-8") as f:
        catalog_map = {x["id"]: x for x in json.load(f)}

    theme_key, theme = get_theme(theme_name or spec.get("theme"))
    pal = theme["colors"]
    h_font = theme["heading_font"]
    b_font = theme["body_font"]
    bd_pt = theme["border_pt"]
    tilt_ov = theme["tilt_override"]

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    slides_data = spec["slides"]
    total = len(slides_data)

    for idx, sd in enumerate(slides_data, start=1):
        slide = prs.slides.add_slide(blank)
        slide.background.fill.solid()
        bg_key = sd.get("bg", "BG")
        if bg_key == "CREAM":
            bg_key = "BG"
        slide.background.fill.fore_color.rgb = resolve_color(bg_key, pal)

        if idx > 1 or sd.get("morph", False):
            set_morph_transition(
                slide,
                dur_ms=sd.get("morph_dur_ms", 1150),
                adv_click=sd.get("adv_click", True),
                adv_tm_ms=sd.get("adv_tm_ms"),
            )

        # Wall & Floor
        wall = sd.get("wall")
        if wall:
            wx, wy, ww, wh = wall["rect"]
            wsh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(wx), Inches(wy), Inches(ww), Inches(wh))
            wsh.name = "!!wall_panel"
            wsh.shadow.inherit = False
            wsh.fill.solid()
            wsh.fill.fore_color.rgb = resolve_color(wall["color"], pal)
            if wall.get("border", True):
                wsh.line.color.rgb = resolve_color("INK", pal)
                wsh.line.width = Pt(bd_pt)
            else:
                wsh.line.fill.background()

        fl = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(6.18), Inches(13.333), Inches(1.32))
        fl.name = "!!floor_strip"
        fl.shadow.inherit = False
        fl.fill.solid()
        fl.fill.fore_color.rgb = resolve_color("FLOOR_TAN", pal)
        fl.line.color.rgb = resolve_color("INK", pal)
        fl.line.width = Pt(bd_pt)

        # Whiteboard (optional)
        wb = sd.get("whiteboard")
        if wb:
            x, y, w, h = wb["rect"]
            add_themed_box(slide, "!!board_outer", x, y, w, h, "BOARD_FRAME", theme, shadow_off=0.06)

            pad = 0.14
            inner = add_themed_box(
                slide, "!!board_inner", x + pad, y + pad, w - 2 * pad, h - 2 * pad,
                "CREAM", theme, border_val="BOARD_INNER_BD", border_pt=max(1.0, bd_pt - 0.25), shadow_off=0.0
            )
            # Remove inner shadow if theme has hard_shadow
            for sh_extra in list(slide.shapes):
                if sh_extra.name == "!!board_inner_sh":
                    sp = sh_extra._element
                    sp.getparent().remove(sp)

            bullets = wb.get("bullets") or []
            if bullets:
                tf = inner.text_frame
                tf.word_wrap = True
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf.margin_left = Inches(0.38)
                tf.margin_right = Inches(0.30)
                tf.margin_top = Inches(wb.get("top_pad", 0.22))
                tf.margin_bottom = Inches(0.18)
                for b_i, line in enumerate(bullets):
                    p = tf.paragraphs[0] if b_i == 0 else tf.add_paragraph()
                    p.space_before = Pt(6)
                    p.space_after = Pt(6)
                    r = p.add_run()
                    r.text = f"• {line}"
                    r.font.name = b_font
                    r.font.size = Pt(wb.get("font_pt", 20))
                    r.font.bold = True
                    r.font.color.rgb = resolve_color("INK", pal)

        # Cards (optional)
        for c in sd.get("cards", []):
            x, y, w, h = c["rect"]
            cname = c["name"]
            card = add_themed_box(slide, cname, x, y, w, h, c.get("color", "CREAM"), theme, shadow_off=0.06)

            tf = card.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.22)
            tf.margin_right = Inches(0.20)
            tf.margin_top = Inches(0.12)
            tf.margin_bottom = Inches(0.12)
            center = c.get("center", False)
            first = True
            if c.get("kpi_tag"):
                p0 = tf.paragraphs[0]
                first = False
                p0.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
                p0.space_after = Pt(4)
                r0 = p0.add_run()
                r0.text = c["kpi_tag"]
                kpi_sz = c.get("kpi_size", 12)
                r0.font.name = h_font if kpi_sz >= 28 else b_font
                r0.font.size = Pt(kpi_sz)
                r0.font.bold = True
                is_accent_card = c.get("color") == "RIBBON_ORANGE"
                kpi_col_key = "ON_RIBBON" if is_accent_card else ("KPI_ACCENT" if kpi_sz >= 28 else "INK")
                r0.font.color.rgb = resolve_color(kpi_col_key, pal)

            txt_key = "ON_RIBBON" if c.get("color") == "RIBBON_ORANGE" else "INK"
            for l_i, line in enumerate(c.get("lines", [])):
                p = tf.paragraphs[0] if (first and l_i == 0) else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
                r = p.add_run()
                r.text = line
                r.font.name = b_font
                r.font.size = Pt(c.get("font_pt", 19))
                r.font.bold = True
                r.font.color.rgb = resolve_color(txt_key, pal)

        # Native Chart (optional)
        ch = sd.get("chart")
        if ch:
            if ch.get("heading"):
                hx, hy, hw, hh = ch["heading_rect"]
                htb = slide.shapes.add_textbox(Inches(hx), Inches(hy), Inches(hw), Inches(hh))
                htb.name = "chart_heading"
                hp = htb.text_frame.paragraphs[0]
                hp.alignment = PP_ALIGN.CENTER
                hr = hp.add_run()
                hr.text = ch["heading"]
                hr.font.name = h_font
                hr.font.size = Pt(18)
                hr.font.bold = True
                hr.font.color.rgb = resolve_color("INK", pal)

            cx, cy, cw, ch_h = ch["rect"]
            chart_data = CategoryChartData()
            chart_data.categories = ch["categories"]
            chart_data.add_series(ch.get("series_name", "Tỷ lệ (%)"), tuple(ch["values"]))
            cf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(cx), Inches(cy), Inches(cw), Inches(ch_h), chart_data)
            cf.name = ch.get("name", "stats_chart")
            chart = cf.chart
            chart.has_legend = False
            chart.has_title = False
            plot = chart.plots[0]
            plot.gap_width = 85
            plot.vary_by_categories = True
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
            dl.number_format = ch.get("number_format", '0"%"')
            dl.font.name = h_font
            dl.font.size = Pt(14)
            dl.font.bold = True
            dl.font.color.rgb = resolve_color("INK", pal)
            bar_cols = ch.get("bar_colors", ["BOARD_FRAME", "WALL_ORANGE", "RIBBON_ORANGE", "WALL_BLUE"])
            for p_i, pt in enumerate(plot.series[0].points):
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = resolve_color(bar_cols[p_i % len(bar_cols)], pal)
                pt.format.line.color.rgb = resolve_color("INK", pal)
                pt.format.line.width = Pt(bd_pt)
            va = chart.value_axis
            va.minimum_scale = 0
            va.maximum_scale = ch.get("max_y", 45)
            va.major_unit = ch.get("step_y", 15)
            va.major_tick_mark = XL_TICK_MARK.NONE
            va.tick_labels.number_format = ch.get("number_format", '0"%"')
            va.tick_labels.font.name = b_font
            va.tick_labels.font.size = Pt(10.5)
            va.tick_labels.font.color.rgb = resolve_color("MUTED_INK", pal)
            ca = chart.category_axis
            ca.major_tick_mark = XL_TICK_MARK.NONE
            ca.tick_labels.font.name = b_font
            ca.tick_labels.font.size = Pt(12)
            ca.tick_labels.font.bold = True
            ca.tick_labels.font.color.rgb = resolve_color("INK", pal)

        # Images / Stickers / Polaroids
        for img_item in sd.get("images", []):
            ix, iy, iw, ih = img_item["rect"]
            if img_item.get("polaroid_raw"):
                raw_p = os.path.join(REPO_ROOT, img_item["polaroid_raw"]) if not os.path.isabs(img_item["polaroid_raw"]) else img_item["polaroid_raw"]
                pol_out = os.path.join(CACHE_PNG_DIR, f"pol_{theme_key}_{idx}_{img_item['name'].replace('!', '')}.png")
                img_path = make_polaroid(raw_p, pol_out, iw, ih, palette=pal)
            else:
                img_path = resolve_asset_png(img_item["asset"], catalog_map)
            pic = slide.shapes.add_picture(img_path, Inches(ix), Inches(iy), Inches(iw), Inches(ih))
            pic.name = img_item["name"]
            if abs(img_item.get("rot", 0.0)) > 0.01:
                pic.rotation = img_item["rot"]

        # 2-tier Tilted Ribbons
        for r_key, r_name in (("rib1", "!!rib1"), ("rib2", "!!rib2")):
            rb = sd.get(r_key)
            if not rb:
                continue
            rx, ry, rw, rh = rb["rect"]
            rot = tilt_ov if tilt_ov is not None else rb.get("rot", 0.0)
            rib_col = rb.get("color", "RIBBON_ORANGE")
            rib = add_themed_box(slide, r_name, rx, ry, rw, rh, rib_col, theme, rot=rot, shadow_off=0.07)
            tf = rib.text_frame
            tf.word_wrap = False
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = rb["text"]
            run.font.name = h_font
            run.font.size = Pt(rb.get("font_pt", 25))
            run.font.bold = True
            run.font.color.rgb = resolve_color("ON_RIBBON", pal)

        # Floor subtitle (optional)
        if sd.get("floor_subtitle"):
            tb = slide.shapes.add_textbox(Inches(6.00), Inches(6.28), Inches(6.75), Inches(0.52))
            tb.name = "floor_subtitle"
            p = tb.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT
            r = p.add_run()
            r.text = sd["floor_subtitle"]
            r.font.name = h_font
            r.font.size = Pt(21)
            r.font.bold = True
            r.font.color.rgb = resolve_color("ON_FLOOR", pal)

        # High-contrast dark footer bar with crisp WHITE source text
        fbar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.02), Inches(13.333), Inches(0.48))
        fbar.name = "!!footer_bar"
        fbar.shadow.inherit = False
        fbar.fill.solid()
        fbar.fill.fore_color.rgb = resolve_color("FOOTER_BAR_BG", pal)
        fbar.line.color.rgb = resolve_color("INK", pal)
        fbar.line.width = Pt(1.0)

        ft = slide.shapes.add_textbox(Inches(0.55), Inches(7.06), Inches(10.80), Inches(0.38))
        ft.name = "footer_source"
        ft.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        fp = ft.text_frame.paragraphs[0]
        fr = fp.add_run()
        fr.text = sd["source"]
        fr.font.name = b_font
        fr.font.size = Pt(10)
        fr.font.bold = True
        fr.font.color.rgb = resolve_color("WHITE", pal)

        pg = slide.shapes.add_textbox(Inches(11.75), Inches(7.06), Inches(1.00), Inches(0.38))
        pg.name = "footer_page"
        pg.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        pp = pg.text_frame.paragraphs[0]
        pp.alignment = PP_ALIGN.RIGHT
        pr = pp.add_run()
        pr.text = f"{idx:02d} / {total:02d}"
        pr.font.name = h_font
        pr.font.size = Pt(11.5)
        pr.font.bold = True
        pr.font.color.rgb = resolve_color("WHITE", pal)

        slide.notes_slide.notes_text_frame.text = sd.get("notes", "")

    os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
    prs.save(out_pptx)
    print(f"Built {total}-slide Morph PPTX [{theme_key}] -> {out_pptx}")


def main():
    parser = argparse.ArgumentParser(description="Build a Multi-Theme Morph PowerPoint deck from a JSON spec.")
    parser.add_argument("spec", nargs="?", help="Path to deck JSON specification")
    parser.add_argument("--out", "-o", help="Output .pptx file path")
    parser.add_argument("--theme", "-t", default=None, help="Theme preset name (see --list-themes)")
    parser.add_argument("--list-themes", action="store_true", help="List all available visual themes")
    args = parser.parse_args()
    if args.list_themes:
        print(f"Available themes ({len(THEMES)}):")
        for k, v in THEMES.items():
            print(f"  {k:<22} | {v['label']}: {v['description']}")
        return
    if not args.spec or not args.out:
        parser.error("spec and --out are required unless --list-themes is used")
    build_from_spec(args.spec, args.out, theme_name=args.theme)


if __name__ == "__main__":
    main()
