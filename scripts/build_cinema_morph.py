import math
import os
import sys
from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK
from lxml import etree

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "scripts"))
from build_deck import set_morph_transition

ORN_DIR = REPO_ROOT / "assets" / "editorial-ornaments"
GIF_DIR = REPO_ROOT / "assets" / "animated-motion"
ART_DIR = Path(os.environ.get("CINEMA_PHOTOS_DIR", str(REPO_ROOT / "assets" / "pre-rendered-core")))

CRIMSON = RGBColor(152, 24, 28)       # #98181C
DEEP_CRIMSON = RGBColor(102, 12, 16)  # #660C10
DARK_FOOTER = RGBColor(58, 7, 10)     # #3A070A
GOLD_YELLOW = RGBColor(250, 204, 21)  # #FACC15
WARM_GOLD = RGBColor(217, 154, 24)    # #D99A18
WHITE = RGBColor(255, 255, 255)
CREAM_TEXT = RGBColor(254, 243, 199)
CHARCOAL = RGBColor(34, 34, 38)
MUTED_DARK = RGBColor(92, 92, 100)


def find_latest_image(patterns):
    for pat in patterns:
        matches = sorted(ART_DIR.glob(f"*{pat}*.jpg"), key=lambda p: p.stat().st_mtime, reverse=True)
        if matches:
            return matches[0]
    raise FileNotFoundError(f"Missing image matching {patterns}")


def set_shape_alpha(shape, alpha_pct):
    """Set solidFill alpha transparency (0..100, where 100 is opaque) via OpenXML a:alpha."""
    NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    solid = shape._element.find(f".//{{{NS_A}}}solidFill")
    if solid is not None and len(solid):
        clr = solid[0]
        for existing in clr.findall(f"{{{NS_A}}}alpha"):
            clr.remove(existing)
        a_el = etree.SubElement(clr, f"{{{NS_A}}}alpha")
        a_el.set("val", str(int(alpha_pct * 1000)))


def add_native_cropped_photo(slide, name, img_path, x, y, w, h, rot=0.0, zoom_focus=(0.5, 0.5)):
    """Add the EXACT same source image with native PowerPoint crop_left/right/top/bottom
    so PowerPoint Morph executes true Ken Burns Pan & Zoom / Mask Reveal (never cross-fading!).
    """
    with Image.open(img_path) as im:
        iw, ih = im.size
    img_ar = iw / ih
    box_ar = w / h

    pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    if abs(rot) > 0.01:
        pic.rotation = rot

    fx, fy = zoom_focus
    if img_ar > box_ar:
        # Image wider than target box -> crop left & right natively
        keep_frac = box_ar / img_ar
        excess = max(0.0, 1.0 - keep_frac)
        pic.crop_left = excess * fx
        pic.crop_right = excess * (1.0 - fx)
        pic.crop_top = 0.0
        pic.crop_bottom = 0.0
    else:
        # Image taller than target box -> crop top & bottom natively
        keep_frac = img_ar / box_ar
        excess = max(0.0, 1.0 - keep_frac)
        pic.crop_top = excess * fy
        pic.crop_bottom = excess * (1.0 - fy)
        pic.crop_left = 0.0
        pic.crop_right = 0.0
    return pic


def add_box(slide, name, shape_type, x, y, w, h, fill_rgb, alpha_pct=100, rot=0.0):
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.name = name
    sh.shadow.inherit = False
    if abs(rot) > 0.01:
        sh.rotation = rot
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_rgb
    if alpha_pct < 100:
        set_shape_alpha(sh, alpha_pct)
    sh.line.fill.background()
    return sh


def add_text(slide, name, x, y, w, h, text, font_name="Segoe UI", size_pt=18, color=CHARCOAL,
             bold=False, italic=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    lines = text if isinstance(text, list) else [text]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(5)
        r = p.add_run()
        r.text = line
        r.font.name = font_name
        r.font.size = Pt(size_pt)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
    return tb


def add_ornament(slide, name, img_path, x, y, w, h, rot=0.0):
    pic = slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    if abs(rot) > 0.01:
        pic.rotation = rot
    return pic


def add_cinema_embers_and_timeline(slide, s_idx, is_dark):
    """Add 24 unified wind-drifting cinema embers + 10-element kinetic timeline bar + 4 architectural rails
    so every transition has fluid, purposeful, non-chaotic motion.
    """
    # 24 Wind-drifting cinema embers (drift diagonally up-right like real cinema embers!)
    for i in range(24):
        base_x = (i * 1.13) % 13.0
        base_y = (i * 0.77) % 6.7
        # Smooth diagonal wind drift across slides
        ex = (base_x + s_idx * 1.35) % 13.0 + 0.15
        ey = (base_y - s_idx * 0.75) % 6.6 + 0.20
        # Keep center reading zone clear on light slides
        if not is_dark and 2.0 < ex < 11.2 and 1.2 < ey < 5.6:
            ey = 0.25 if (i % 2 == 0) else 6.65
        sz = 0.055 + (i % 3) * 0.03
        shp = MSO_SHAPE.DIAMOND if i % 2 == 0 else MSO_SHAPE.OVAL
        col = GOLD_YELLOW if is_dark else (WARM_GOLD if i % 2 == 0 else CRIMSON)
        sh = add_box(slide, f"!!ember_{i:02d}", shp, ex, ey, sz, sz, col, alpha_pct=65 if is_dark else 45, rot=(i * 30 + s_idx * 55) % 360)

    # Kinetic bottom timeline track (slides & highlights active chapter 1..8)
    add_box(slide, "!!track_bar", MSO_SHAPE.RECTANGLE, 4.30, 6.86, 4.73, 0.025, GOLD_YELLOW if is_dark else CRIMSON, alpha_pct=55)
    for i in range(8):
        nx = 4.30 + i * (4.73 / 7.0)
        is_cur = (i + 1 == s_idx)
        add_box(slide, f"!!track_dot_{i}", MSO_SHAPE.OVAL, nx - 0.04, 6.83, 0.08, 0.08,
                GOLD_YELLOW if is_cur else (CREAM_TEXT if is_dark else MUTED_DARK), alpha_pct=100 if is_cur else 60)
    # Active glowing ring that physically glides along the timeline track!
    cur_x = 4.30 + (s_idx - 1) * (4.73 / 7.0)
    ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cur_x - 0.10), Inches(6.77), Inches(0.20), Inches(0.20))
    ring.name = "!!track_active_ring"
    ring.shadow.inherit = False
    ring.fill.background()
    ring.line.color.rgb = GOLD_YELLOW if is_dark else CRIMSON
    ring.line.width = Pt(2.0)


def add_footer(slide, source_text, page_idx, total_pages):
    add_box(slide, "!!footer_bar", MSO_SHAPE.RECTANGLE, 0.0, 7.10, 13.333, 0.40, DARK_FOOTER)
    add_text(slide, "footer_source", 0.55, 7.12, 10.90, 0.36, source_text,
             font_name="Segoe UI", size_pt=9.5, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, "footer_page", 11.65, 7.12, 1.15, 0.36, f"{page_idx:02d} / {total_pages:02d}",
             font_name="Palatino Linotype", size_pt=10.5, color=WHITE, bold=True, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def build_v4_pro_morph(out_pptx):
    img_tank = find_latest_image(["hero_tank_victory"])
    img_north = find_latest_image(["northern_vietnam"])
    img_bentree = find_latest_image(["ben_tre_1960s"])
    img_trail = find_latest_image(["ho_chi_minh_trail"])
    img_coastal = find_latest_image(["spring_1975_coastal"])
    img_reunify = find_latest_image(["april_30_1975_reunification"])

    orn_star = GIF_DIR / "animated_star_pulse.gif"
    orn_drum = GIF_DIR / "animated_dong_son.gif"
    orn_lotus = ORN_DIR / "lotus_ornament.png"
    orn_seal = ORN_DIR / "crimson_seal.png"
    orn_dove = GIF_DIR / "animated_dove_fly.gif"
    orn_flag = GIF_DIR / "animated_flag_wave.gif"
    orn_embers_gif = GIF_DIR / "animated_embers_float.gif"
    orn_laurel = ORN_DIR / "laurel_wreath.png"
    orn_filigree = ORN_DIR / "corner_filigree.png"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    total = 8

    all_photos = {
        "!!photo_a": img_tank,
        "!!photo_b": img_north,
        "!!photo_c": img_bentree,
        "!!photo_d": img_trail,
        "!!photo_e": img_coastal,
        "!!photo_f": img_reunify,
    }

    def place_photos_native(slide, cfg):
        for name, (x, y, w, h, rot, focus) in cfg.items():
            add_native_cropped_photo(slide, name, all_photos[name], x, y, w, h, rot=rot, zoom_focus=focus)

    def place_rails(slide, rail_cfg, is_dark):
        col = GOLD_YELLOW if is_dark else CRIMSON
        for rname, (x, y, w, h, rot) in rail_cfg.items():
            add_box(slide, rname, MSO_SHAPE.RECTANGLE, x, y, w, h, col, alpha_pct=85, rot=rot)

    def place_hero_ornaments(slide, ocfg):
        om = {
            "!!orn_drum": orn_drum,
            "!!orn_star": orn_star,
            "!!orn_lotus": orn_lotus,
            "!!orn_seal": orn_seal,
            "!!orn_dove": orn_dove,
            "!!orn_dove_2": orn_dove,
            "!!orn_flag": orn_flag,
            "!!orn_embers_1": orn_embers_gif,
            "!!orn_embers_2": orn_embers_gif,
            "!!orn_laurel": orn_laurel,
            "!!orn_filigree_tl": orn_filigree,
            "!!orn_filigree_br": orn_filigree,
        }
        for nm, (x, y, w, h, rot) in ocfg.items():
            add_ornament(slide, nm, om[nm], x, y, w, h, rot=rot)

    # ==================================================================
    # SLIDE 1: CINEMA FULL-BLEED HERO + DIAGONAL CRIMSON SCRIM CURTAIN
    # ==================================================================
    s1 = prs.slides.add_slide(blank)
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = DEEP_CRIMSON

    # Stage ALL 6 photos using EXACT same files + native crop!
    place_photos_native(s1, {
        "!!photo_a": (0.0, 0.0, 13.333, 7.10, 0.0, (0.35, 0.45)),
        "!!photo_b": (0.0, 7.40, 13.333, 3.85, 0.0, (0.5, 0.5)),     # Waits right below for Slide 2 vertical rise!
        "!!photo_c": (13.80, 2.30, 3.85, 2.55, 0.0, (0.5, 0.5)),
        "!!photo_d": (13.80, 4.90, 3.85, 2.55, 0.0, (0.5, 0.5)),
        "!!photo_e": (-4.20, 3.48, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_f": (3.50, 7.80, 6.30, 3.50, 0.0, (0.5, 0.5)),
    })

    # Liquid Morph Curtains (Right dark-crimson translucent scrim on Slide 1 -> transforms on Slide 2!)
    add_box(s1, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 5.45, 0.0, 7.90, 7.10, DEEP_CRIMSON, alpha_pct=84)
    add_box(s1, "!!curtain_white", MSO_SHAPE.RECTANGLE, 0.0, -3.60, 13.333, 3.30, WHITE, alpha_pct=100)  # Waits above!
    add_box(s1, "!!circle_wipe", MSO_SHAPE.OVAL, 12.60, -1.20, 1.80, 1.80, CRIMSON, alpha_pct=92)

    # Parallax Layer 1: Giant translucent background year
    add_text(s1, "!!parallax_year", 5.75, 0.15, 7.20, 2.60, "1975",
             font_name="Impact", size_pt=165, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.RIGHT)
    # Dim watermark year via subtle overlay or keep clean on dark crimson
    add_box(s1, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 5.45, 0.0, 7.90, 2.80, DEEP_CRIMSON, alpha_pct=78)

    place_hero_ornaments(s1, {
        "!!orn_drum": (9.70, -0.75, 4.40, 4.40, 0.0),
        "!!orn_star": (6.05, 0.60, 1.15, 1.15, -15.0),
        "!!orn_lotus": (9.65, 4.55, 2.90, 0.85, 0.0),
        "!!orn_seal": (11.45, 5.35, 1.25, 1.25, -8.0),
        "!!orn_dove": (5.85, 5.60, 1.10, 0.88, -10.0),
        "!!orn_laurel": (-1.60, 0.50, 1.10, 1.10, 0.0),
        "!!orn_filigree_tl": (0.20, 0.20, 1.15, 1.15, 0.0),
        "!!orn_filigree_br": (12.00, 5.78, 1.15, 1.15, 180.0),
        "!!orn_dove_2": (4.60, 0.70, 1.05, 0.84, 8.0),
        "!!orn_flag": (11.55, 0.40, 1.25, 0.96, 0.0),
        "!!orn_embers_1": (0.20, 2.20, 5.20, 4.40, 0.0),
        "!!orn_embers_2": (6.20, 1.80, 6.80, 5.00, 0.0),
    })
    place_rails(s1, {
        "!!rail_1": (5.43, 0.0, 0.05, 7.10, 0.0),
        "!!rail_2": (9.50, 4.48, 3.10, 0.05, 0.0),
        "!!rail_3": (0.45, 6.65, 3.50, 0.03, 0.0),
        "!!rail_4": (9.35, 6.65, 3.50, 0.03, 0.0),
    }, True)
    add_cinema_embers_and_timeline(s1, 1, True)

    add_text(s1, "!!title_sub", 6.00, 1.45, 6.60, 0.78, "Cuộc kháng chiến",
             font_name="Segoe Script", size_pt=32, color=WHITE, bold=True, align=PP_ALIGN.RIGHT)
    add_text(s1, "!!title_main", 5.75, 2.22, 6.90, 2.25, ["CHỐNG MỸ,", "CỨU NƯỚC"],
             font_name="Impact", size_pt=66, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.RIGHT)
    add_text(s1, "!!subtitle_year", 6.20, 5.30, 5.05, 0.65, "(1954 – 1975)",
             font_name="Palatino Linotype", size_pt=28, color=CREAM_TEXT, bold=True, align=PP_ALIGN.RIGHT)
    add_footer(s1, "Nguồn: SGK Lịch sử 12 (NXB Giáo dục Việt Nam) & Bảo tàng Lịch sử Quân sự Việt Nam.", 1, total)

    # ==================================================================
    # SLIDE 2: WHITE CURTAIN SWEEPS DOWN + PHOTO_B RISES FULL-BLEED!
    # ==================================================================
    s2 = prs.slides.add_slide(blank)
    set_morph_transition(s2, dur_ms=1250)
    s2.background.fill.solid()
    s2.background.fill.fore_color.rgb = WHITE

    # !!curtain_white physically drops down from top into upper half (0..3.28")!
    # !!curtain_crimson slides smoothly to the right edge as a sleek crimson accent strip!
    add_box(s2, "!!curtain_white", MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 3.30, WHITE, alpha_pct=100)
    add_box(s2, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 13.08, 0.0, 0.26, 3.30, CRIMSON, alpha_pct=100)
    add_box(s2, "!!circle_wipe", MSO_SHAPE.OVAL, 13.60, -1.50, 1.60, 1.60, CRIMSON, alpha_pct=92)

    # !!photo_b rises smoothly from bottom edge into full-bleed bottom (3.28..7.10")!
    # !!photo_a zooms & pans smoothly to off-canvas left!
    place_photos_native(s2, {
        "!!photo_b": (0.0, 3.28, 13.333, 3.82, 0.0, (0.5, 0.45)),
        "!!photo_a": (-6.00, 0.0, 5.50, 3.20, 0.0, (0.35, 0.45)),
        "!!photo_c": (4.75, 7.60, 3.85, 2.55, 0.0, (0.5, 0.5)),
        "!!photo_d": (8.85, 7.60, 3.85, 2.55, 0.0, (0.5, 0.5)),
        "!!photo_e": (-4.20, 3.48, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_f": (3.50, 7.80, 6.30, 3.50, 0.0, (0.5, 0.5)),
    })

    add_text(s2, "!!parallax_year", 3.60, 0.05, 5.50, 2.20, "1954",
             font_name="Impact", size_pt=145, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_box(s2, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 3.60, 0.0, 5.50, 2.50, WHITE, alpha_pct=86)

    place_hero_ornaments(s2, {
        "!!orn_drum": (-0.95, -0.95, 3.40, 3.40, 45.0),
        "!!orn_star": (6.20, 0.40, 0.90, 0.90, 0.0),
        "!!orn_lotus": (3.25, 2.18, 2.10, 0.62, 0.0),
        "!!orn_seal": (11.75, 2.18, 0.95, 0.95, 6.0),
        "!!orn_dove": (10.55, 2.20, 1.00, 0.80, 5.0),
        "!!orn_laurel": (5.95, 1.48, 0.92, 0.92, 8.0),
        "!!orn_filigree_tl": (0.18, 0.18, 0.90, 0.90, 0.0),
        "!!orn_filigree_br": (12.25, 6.00, 0.90, 0.90, 180.0),
        "!!orn_dove_2": (9.40, 2.15, 0.95, 0.76, -5.0),
        "!!orn_flag": (5.55, 2.18, 0.95, 0.74, 0.0),
        "!!orn_embers_1": (0.20, 3.40, 5.80, 3.50, 0.0),
        "!!orn_embers_2": (7.20, 3.40, 5.80, 3.50, 0.0),
    })
    place_rails(s2, {
        "!!rail_1": (0.0, 3.25, 13.333, 0.045, 0.0),   # Vertical divider morphs into horizontal horizon bar!
        "!!rail_2": (0.72, 2.48, 2.40, 0.05, 0.0),
        "!!rail_3": (7.35, 2.38, 3.00, 0.03, 0.0),
        "!!rail_4": (0.45, 6.86, 3.40, 0.025, 0.0),
    }, False)
    add_cinema_embers_and_timeline(s2, 2, False)

    add_text(s2, "!!title_main", 0.70, 0.35, 6.20, 1.25, "GIỚI THIỆU",
             font_name="Impact", size_pt=62, color=GOLD_YELLOW, bold=True)
    add_text(s2, "!!title_sub", 0.72, 1.62, 6.60, 0.68, "Bối cảnh lịch sử 1954 – 1975",
             font_name="Segoe Script", size_pt=24, color=CRIMSON, bold=True)
    add_text(
        s2, "!!body_intro", 7.35, 0.50, 5.35, 1.85,
        "Sau Hiệp định Giơ-ne-vơ 1954, đất nước tạm thời chia cắt hai miền. "
        "Nhân dân bước vào 21 năm trường kỳ kháng chiến để bảo vệ miền Bắc và giải phóng miền Nam.",
        font_name="Segoe UI", size_pt=14.5, color=CHARCOAL, align=PP_ALIGN.RIGHT
    )
    add_footer(s2, "Nguồn: Hiệp định Giơ-ne-vơ (7/1954) & Giáo trình Lịch sử Đảng Cộng sản Việt Nam.", 2, total)

    # ==================================================================
    # SLIDE 3: GIANT CRIMSON CIRCLE WIPE FLOODS SLIDE + 3-PHOTO ACCORDION!
    # ==================================================================
    s3 = prs.slides.add_slide(blank)
    set_morph_transition(s3, dur_ms=1300)
    s3.background.fill.solid()
    s3.background.fill.fore_color.rgb = CRIMSON

    # !!circle_wipe expands to flood the entire slide in Crimson! !!curtain_white slides out top!
    add_box(s3, "!!circle_wipe", MSO_SHAPE.OVAL, -3.50, -4.50, 20.50, 16.50, CRIMSON, alpha_pct=100)
    add_box(s3, "!!curtain_white", MSO_SHAPE.RECTANGLE, 0.0, -3.60, 13.333, 3.30, WHITE, alpha_pct=100)
    add_box(s3, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 0.14, GOLD_YELLOW, alpha_pct=90)

    add_text(s3, "!!parallax_year", 2.20, 0.0, 9.00, 2.40, "1960",
             font_name="Impact", size_pt=160, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_box(s3, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 2.20, 0.0, 9.00, 2.40, CRIMSON, alpha_pct=86)

    # !!photo_b compresses smoothly from full-bleed bottom into left card; !!photo_c & !!photo_d glide up into center & right!
    place_photos_native(s3, {
        "!!photo_b": (0.65, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_c": (4.75, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_d": (8.85, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_a": (-4.50, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_e": (13.80, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_f": (3.50, 7.80, 6.30, 3.50, 0.0, (0.5, 0.5)),
    })

    place_hero_ornaments(s3, {
        "!!orn_drum": (10.10, 4.30, 3.80, 3.80, 90.0),
        "!!orn_star": (0.65, 0.35, 1.00, 1.00, 18.0),
        "!!orn_lotus": (5.52, 1.62, 2.30, 0.68, 0.0),
        "!!orn_seal": (11.65, 0.35, 1.00, 1.00, -5.0),
        "!!orn_dove": (10.45, 0.40, 1.00, 0.80, -6.0),
        "!!orn_laurel": (1.75, 0.35, 0.95, 0.95, -8.0),
        "!!orn_filigree_tl": (0.18, 0.18, 0.95, 0.95, 0.0),
        "!!orn_filigree_br": (12.20, 5.95, 0.95, 0.95, 180.0),
        "!!orn_dove_2": (2.95, 0.42, 0.95, 0.76, 6.0),
        "!!orn_flag": (11.65, 5.65, 1.10, 0.85, 0.0),
        "!!orn_embers_1": (0.40, 1.80, 6.00, 4.80, 0.0),
        "!!orn_embers_2": (6.80, 1.80, 6.00, 4.80, 0.0),
    })
    place_rails(s3, {
        "!!rail_1": (0.65, 2.22, 3.85, 0.04, 0.0),
        "!!rail_2": (4.75, 2.22, 3.85, 0.04, 0.0),
        "!!rail_3": (8.85, 2.22, 3.85, 0.04, 0.0),
        "!!rail_4": (5.16, 1.85, 3.00, 0.035, 0.0),
    }, True)
    add_cinema_embers_and_timeline(s3, 3, True)

    add_text(s3, "!!title_main", 1.80, 0.30, 9.73, 0.88, "NHIỆM VỤ HAI MIỀN",
             font_name="Impact", size_pt=48, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_text(s3, "!!title_sub", 1.80, 1.15, 9.73, 0.58, "Hậu phương lớn & Tiền tuyến anh dũng",
             font_name="Segoe Script", size_pt=21, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

    captions = [
        ("MIỀN BẮC XHCN", "Xây dựng hậu phương vững mạnh,\nchi viện sức người và sức của."),
        ("MIỀN NAM ĐẤU TRANH", "Giữ gìn lực lượng, làm nên\nphong trào Đồng Khởi 1960."),
        ("ĐƯỜNG TRƯỜNG SƠN", "Tuyến chi viện chiến lược\nnối liền hậu phương – tiền tuyến."),
    ]
    for idx, (cap_t, cap_b) in enumerate(captions):
        gx = 0.65 + idx * 4.10
        add_text(s3, f"!!gal_t_{idx}", gx, 4.98, 3.85, 0.42, cap_t,
                 font_name="Palatino Linotype", size_pt=16, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
        add_text(s3, f"!!gal_b_{idx}", gx, 5.44, 3.85, 1.15, cap_b,
                 font_name="Segoe UI", size_pt=13.5, color=WHITE, align=PP_ALIGN.CENTER)
    add_footer(s3, "Nguồn: Văn kiện Đại hội Đảng toàn quốc lần thứ III (9/1960) & SGK Lịch sử 12.", 3, total)

    # ==================================================================
    # SLIDE 4: PHOTO_C EXPANDS FULL-HEIGHT LEFT + WHITE CURTAIN SWEEPS RIGHT!
    # ==================================================================
    s4 = prs.slides.add_slide(blank)
    set_morph_transition(s4, dur_ms=1350)
    s4.background.fill.solid()
    s4.background.fill.fore_color.rgb = WHITE

    # !!curtain_white sweeps in to cover right 61%, !!circle_wipe shrinks neatly off top-left
    add_box(s4, "!!curtain_white", MSO_SHAPE.RECTANGLE, 5.20, 0.0, 8.133, 7.10, WHITE, alpha_pct=100)
    add_box(s4, "!!circle_wipe", MSO_SHAPE.OVAL, -2.50, -2.50, 2.00, 2.00, CRIMSON, alpha_pct=90)
    add_box(s4, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 5.20, 0.0, 0.08, 7.10, GOLD_YELLOW, alpha_pct=100)

    # !!photo_c seamlessly expands from center gallery card to full-height left (native crop zoom!)
    place_photos_native(s4, {
        "!!photo_c": (0.0, 0.0, 5.20, 7.10, 0.0, (0.45, 0.50)),
        "!!photo_b": (-4.50, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_d": (13.80, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_a": (-4.50, 4.80, 3.85, 2.20, 0.0, (0.5, 0.45)),
        "!!photo_e": (13.80, 4.80, 3.85, 2.20, 0.0, (0.5, 0.45)),
        "!!photo_f": (3.50, 7.80, 6.30, 3.50, 0.0, (0.5, 0.5)),
    })

    add_text(s4, "!!parallax_year", 7.80, 3.60, 5.20, 2.80, "1960",
             font_name="Impact", size_pt=155, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.RIGHT)
    add_box(s4, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 7.50, 3.50, 5.70, 3.00, WHITE, alpha_pct=86)

    place_hero_ornaments(s4, {
        "!!orn_drum": (10.40, 4.35, 3.40, 3.40, 135.0),
        "!!orn_star": (11.80, 0.35, 0.90, 0.90, 0.0),
        "!!orn_lotus": (8.45, 1.65, 1.90, 0.56, 0.0),
        "!!orn_seal": (11.75, 5.80, 0.95, 0.95, 8.0),
        "!!orn_dove": (10.60, 5.90, 0.95, 0.78, 0.0),
        "!!orn_laurel": (10.75, 0.38, 0.90, 0.90, 0.0),
        "!!orn_filigree_tl": (0.18, 0.18, 0.90, 0.90, 0.0),
        "!!orn_filigree_br": (12.25, 6.00, 0.90, 0.90, 180.0),
        "!!orn_dove_2": (9.40, 2.15, 0.95, 0.76, -5.0),
        "!!orn_flag": (5.55, 2.18, 0.95, 0.74, 0.0),
        "!!orn_embers_1": (0.20, 3.40, 5.80, 3.50, 0.0),
        "!!orn_embers_2": (7.20, 3.40, 5.80, 3.50, 0.0),
    })
    place_rails(s4, {
        "!!rail_1": (5.80, 1.92, 2.50, 0.05, 0.0),
        "!!rail_2": (6.26, 2.85, 0.035, 3.20, 0.0),    # Vertical spine connecting the 3 year badges!
        "!!rail_3": (5.80, 6.65, 6.80, 0.025, 0.0),
        "!!rail_4": (0.20, 6.65, 4.80, 0.025, 0.0),
    }, False)
    add_cinema_embers_and_timeline(s4, 4, False)

    add_text(s4, "!!title_main", 5.80, 0.42, 6.00, 0.88, "PHONG TRÀO ĐỒNG KHỞI",
             font_name="Impact", size_pt=42, color=CRIMSON, bold=True)
    add_text(s4, "!!title_sub", 5.80, 1.30, 6.95, 0.50, "Bước ngoặt chuyển sang thế tiến công (1954 – 1960)",
             font_name="Segoe Script", size_pt=15.5, color=MUTED_DARK, bold=True)

    nodes = [
        ("1954", "Giữ gìn lực lượng", "Đấu tranh chính trị, bảo toàn cơ sở cách mạng miền Nam."),
        ("1959", "Nghị quyết 15 ra đời", "Kết hợp đấu tranh chính trị với khởi nghĩa vũ trang."),
        ("1960", "Đồng Khởi Bến Tre", "Phá vỡ từng mảng bộ máy kìm kẹp, lập Mặt trận Dân tộc."),
    ]
    for i, (yr, hd, desc) in enumerate(nodes):
        ny = 2.42 + i * 1.45
        badge = add_box(s4, f"!!tl_badge_{i}", MSO_SHAPE.OVAL, 5.80, ny, 0.95, 0.95, CRIMSON if i != 2 else WARM_GOLD)
        btf = badge.text_frame
        btf.word_wrap = False
        btf.margin_left = Inches(0.02)
        btf.margin_right = Inches(0.02)
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        bp = btf.paragraphs[0]
        bp.alignment = PP_ALIGN.CENTER
        br = bp.add_run()
        br.text = yr
        br.font.name = "Impact"
        br.font.size = Pt(18)
        br.font.color.rgb = WHITE if i != 2 else CHARCOAL

        add_text(s4, f"!!tl_h_{i}", 7.00, ny + 0.02, 5.20, 0.40, hd,
                 font_name="Palatino Linotype", size_pt=18, color=CRIMSON, bold=True)
        add_text(s4, f"!!tl_d_{i}", 7.00, ny + 0.42, 5.20, 0.65, desc,
                 font_name="Segoe UI", size_pt=14, color=CHARCOAL)
    add_footer(s4, "Nguồn: Nghị quyết 15 Trung ương (1/1959) & Tư liệu Đồng Khởi Bến Tre (1960).", 4, total)

    # ==================================================================
    # SLIDE 5: DEEP CRIMSON SPLIT-CURTAIN + PHOTO_D & PHOTO_A GLIDE IN!
    # ==================================================================
    s5 = prs.slides.add_slide(blank)
    set_morph_transition(s5, dur_ms=1300)
    s5.background.fill.solid()
    s5.background.fill.fore_color.rgb = DEEP_CRIMSON

    # !!curtain_crimson floods back across the whole canvas; !!curtain_white sweeps out right!
    add_box(s5, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 7.10, DEEP_CRIMSON, alpha_pct=100)
    add_box(s5, "!!curtain_white", MSO_SHAPE.RECTANGLE, 13.60, 0.0, 8.00, 7.10, WHITE, alpha_pct=100)
    add_box(s5, "!!circle_wipe", MSO_SHAPE.OVAL, -2.50, 5.50, 2.20, 2.20, CRIMSON, alpha_pct=85)

    add_text(s5, "!!parallax_year", 2.20, 0.0, 9.00, 2.40, "1968",
             font_name="Impact", size_pt=160, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_box(s5, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 2.20, 0.0, 9.00, 2.40, DEEP_CRIMSON, alpha_pct=86)

    place_photos_native(s5, {
        "!!photo_d": (0.80, 4.80, 5.20, 1.90, 0.0, (0.5, 0.5)),
        "!!photo_a": (7.15, 4.80, 5.20, 1.90, 0.0, (0.4, 0.45)),
        "!!photo_c": (-5.50, 0.0, 5.20, 7.10, 0.0, (0.45, 0.50)),
        "!!photo_b": (-4.50, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_e": (13.80, 3.48, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_f": (3.50, 7.80, 6.30, 3.50, 0.0, (0.5, 0.5)),
    })

    place_hero_ornaments(s5, {
        "!!orn_drum": (-0.80, 4.00, 3.60, 3.60, 180.0),
        "!!orn_star": (0.65, 0.35, 1.00, 1.00, -12.0),
        "!!orn_lotus": (5.62, 1.72, 2.10, 0.62, 0.0),
        "!!orn_seal": (11.65, 0.35, 1.00, 1.00, -5.0),
        "!!orn_dove": (10.50, 0.40, 1.00, 0.80, 8.0),
        "!!orn_laurel": (1.75, 0.35, 0.95, 0.95, 12.0),
        "!!orn_filigree_tl": (0.18, 0.18, 0.95, 0.95, 0.0),
        "!!orn_filigree_br": (12.20, 5.95, 0.95, 0.95, 180.0),
        "!!orn_dove_2": (2.95, 0.42, 0.95, 0.76, 6.0),
        "!!orn_flag": (11.65, 5.65, 1.10, 0.85, 0.0),
        "!!orn_embers_1": (0.40, 1.80, 6.00, 4.80, 0.0),
        "!!orn_embers_2": (6.80, 1.80, 6.00, 4.80, 0.0),
    })
    place_rails(s5, {
        "!!rail_1": (6.64, 2.15, 0.045, 4.55, 0.0),     # Center gold spine!
        "!!rail_2": (0.80, 4.72, 5.20, 0.035, 0.0),
        "!!rail_3": (7.15, 4.72, 5.20, 0.035, 0.0),
        "!!rail_4": (4.66, 1.98, 4.00, 0.025, 0.0),
    }, True)
    add_cinema_embers_and_timeline(s5, 5, True)

    add_text(s5, "!!title_main", 1.80, 0.30, 9.73, 0.88, "PHÁ SẢN CHIẾN LƯỢC MỸ",
             font_name="Impact", size_pt=46, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_text(s5, "!!title_sub", 1.80, 1.18, 9.73, 0.54, "Giai đoạn 1961 – 1968: Liên tiếp đánh bại hai chiến lược",
             font_name="Segoe Script", size_pt=18, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

    add_text(s5, "!!col_l_yr", 0.80, 2.20, 4.10, 0.50, "1961 – 1965",
             font_name="Impact", size_pt=28, color=GOLD_YELLOW)
    add_text(s5, "!!col_l_h", 0.80, 2.75, 5.40, 0.50, "Đánh bại \"Chiến tranh đặc biệt\"",
             font_name="Palatino Linotype", size_pt=21, color=WHITE, bold=True)
    add_text(s5, "!!col_l_b", 0.80, 3.35, 5.40, 1.35,
             ["• Chiến thắng Ấp Bắc (1963) mở đầu phong trào thi đua.",
              "• Các chiến thắng Bình Giã, Ba Gia, Đồng Xoài."],
             font_name="Segoe UI", size_pt=15, color=CREAM_TEXT)

    add_text(s5, "!!col_r_yr", 7.15, 2.20, 5.40, 0.50, "1965 – 1968",
             font_name="Impact", size_pt=28, color=GOLD_YELLOW)
    add_text(s5, "!!col_r_h", 7.15, 2.75, 5.40, 0.50, "Đánh bại \"Chiến tranh cục bộ\"",
             font_name="Palatino Linotype", size_pt=21, color=WHITE, bold=True)
    add_text(s5, "!!col_r_b", 7.15, 3.35, 5.40, 1.35,
             ["• Chiến thắng Vạn Tường (1965) & hai mùa khô.",
              "• Tổng tiến công Mậu Thân 1968 mở đàm phán Paris."],
             font_name="Segoe UI", size_pt=15, color=CREAM_TEXT)
    add_footer(s5, "Nguồn: Lịch sử Quân sự Việt Nam tập 10 & Tư liệu Hội nghị Paris (1968–1973).", 5, total)

    # ==================================================================
    # SLIDE 6: WHITE CURTAIN SWEEPS IN FROM RIGHT + NATIVE EDITABLE CHART
    # ==================================================================
    s6 = prs.slides.add_slide(blank)
    set_morph_transition(s6, dur_ms=1300)
    s6.background.fill.solid()
    s6.background.fill.fore_color.rgb = WHITE

    add_box(s6, "!!curtain_white", MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 7.10, WHITE, alpha_pct=100)
    add_box(s6, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 0.0, 0.0, 0.22, 7.10, CRIMSON, alpha_pct=100)
    add_box(s6, "!!circle_wipe", MSO_SHAPE.OVAL, -2.50, -2.50, 1.80, 1.80, CRIMSON, alpha_pct=90)

    add_text(s6, "!!parallax_year", 0.50, 0.10, 5.20, 2.40, "75%",
             font_name="Impact", size_pt=150, color=GOLD_YELLOW, bold=True)
    add_box(s6, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 0.40, 0.0, 5.30, 2.50, WHITE, alpha_pct=88)

    place_photos_native(s6, {
        "!!photo_a": (0.72, 5.42, 2.20, 1.25, 0.0, (0.4, 0.45)),
        "!!photo_d": (3.08, 5.42, 1.35, 1.25, 0.0, (0.5, 0.5)),
        "!!photo_e": (13.80, 3.48, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_b": (-4.50, 2.30, 3.85, 2.55, 0.0, (0.5, 0.45)),
        "!!photo_c": (-4.50, 5.00, 3.85, 2.15, 0.0, (0.5, 0.45)),
        "!!photo_f": (3.50, 7.80, 6.30, 3.50, 0.0, (0.5, 0.5)),
    })

    place_hero_ornaments(s6, {
        "!!orn_drum": (-0.70, 4.10, 3.40, 3.40, 225.0),
        "!!orn_star": (4.75, 0.45, 0.90, 0.90, 18.0),
        "!!orn_lotus": (3.05, 2.00, 1.90, 0.56, 0.0),
        "!!orn_seal": (4.60, 5.55, 1.00, 1.00, 4.0),
        "!!orn_dove": (4.65, 4.65, 0.95, 0.78, -8.0),
        "!!orn_laurel": (5.80, 0.40, 0.85, 0.85, -10.0),
        "!!orn_filigree_tl": (0.28, 0.18, 0.85, 0.85, 0.0),
        "!!orn_filigree_br": (12.25, 6.00, 0.85, 0.85, 180.0),
        "!!orn_dove_2": (3.70, 0.45, 0.90, 0.72, -6.0),
        "!!orn_flag": (11.75, 5.75, 1.00, 0.78, 0.0),
        "!!orn_embers_1": (-5.50, 2.00, 4.00, 3.00, 0.0),
        "!!orn_embers_2": (13.80, 2.00, 4.00, 3.00, 0.0),
    })
    place_rails(s6, {
        "!!rail_1": (0.72, 2.28, 2.20, 0.05, 0.0),
        "!!rail_2": (0.72, 5.30, 3.70, 0.03, 0.0),
        "!!rail_3": (5.65, 0.85, 0.03, 5.60, 0.0),
        "!!rail_4": (5.85, 6.55, 6.70, 0.03, 0.0),
    }, False)
    add_cinema_embers_and_timeline(s6, 6, False)

    add_text(s6, "!!title_main", 0.70, 0.48, 4.20, 1.00, "BƯỚC NGOẶT",
             font_name="Impact", size_pt=50, color=GOLD_YELLOW, bold=True)
    add_text(s6, "!!title_sub", 0.72, 1.48, 4.90, 0.65, "Thế và lực qua 4 giai đoạn",
             font_name="Segoe Script", size_pt=22, color=CRIMSON, bold=True)
    add_text(
        s6, "!!chart_notes", 0.72, 2.68, 4.80, 2.50,
        ["1. Giữ vững lực lượng & Đồng Khởi (1954–1960).",
         "2. Phá sản Chiến tranh đặc biệt (1961–1965).",
         "3. Tạo bước ngoặt Mậu Thân & Paris (1965–1968).",
         "4. Tổng tiến công toàn thắng (1969–1975)."],
        font_name="Segoe UI", size_pt=14.5, color=CHARCOAL
    )

    chart_data = CategoryChartData()
    chart_data.categories = ["1954-1960", "1961-1965", "1965-1968", "1969-1975"]
    chart_data.add_series("Thế tiến công (%)", (45, 65, 82, 100))
    cf = s6.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5.85), Inches(0.85), Inches(6.70), Inches(5.60), chart_data)
    cf.name = "!!victory_chart"
    chart = cf.chart
    chart.has_legend = False
    chart.has_title = False
    plot = chart.plots[0]
    plot.gap_width = 80
    plot.vary_by_categories = True
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.number_format = '0"%"'
    dl.font.name = "Impact"
    dl.font.size = Pt(16)
    dl.font.color.rgb = CRIMSON
    bar_colors = [RGBColor(180, 130, 50), WARM_GOLD, CRIMSON, DEEP_CRIMSON]
    for p_i, pt in enumerate(plot.series[0].points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = bar_colors[p_i]
        pt.format.line.fill.background()
    va = chart.value_axis
    va.minimum_scale = 0
    va.maximum_scale = 115
    va.major_unit = 25
    va.major_tick_mark = XL_TICK_MARK.NONE
    va.tick_labels.number_format = '0"%"'
    va.tick_labels.font.name = "Segoe UI"
    va.tick_labels.font.size = Pt(11)
    va.tick_labels.font.color.rgb = MUTED_DARK
    ca = chart.category_axis
    ca.major_tick_mark = XL_TICK_MARK.NONE
    ca.tick_labels.font.name = "Segoe UI"
    ca.tick_labels.font.size = Pt(13)
    ca.tick_labels.font.bold = True
    ca.tick_labels.font.color.rgb = CHARCOAL
    add_footer(s6, "Nguồn: Tổng hợp tiến trình SGK Lịch sử 12 (chỉ số minh họa thế tiến công qua giai đoạn).", 6, total)

    # ==================================================================
    # SLIDE 7: CRIMSON CIRCLE WIPE + 3-CAMPAIGN SPRING 1975 UNFOLD!
    # ==================================================================
    s7 = prs.slides.add_slide(blank)
    set_morph_transition(s7, dur_ms=1350)
    s7.background.fill.solid()
    s7.background.fill.fore_color.rgb = CRIMSON

    add_box(s7, "!!circle_wipe", MSO_SHAPE.OVAL, -3.50, -4.50, 20.50, 16.50, CRIMSON, alpha_pct=100)
    add_box(s7, "!!curtain_white", MSO_SHAPE.RECTANGLE, -13.60, 0.0, 13.333, 7.10, WHITE, alpha_pct=100)
    add_box(s7, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 0.14, GOLD_YELLOW, alpha_pct=90)

    add_text(s7, "!!parallax_year", 2.20, 0.0, 9.00, 2.40, "1975",
             font_name="Impact", size_pt=160, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_box(s7, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 2.20, 0.0, 9.00, 2.40, CRIMSON, alpha_pct=86)

    # !!photo_d & !!photo_a expand from Slide 6 insets into columns 1 & 3; !!photo_e sweeps in from right into column 2!
    place_photos_native(s7, {
        "!!photo_d": (0.65, 3.48, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_e": (4.75, 3.48, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_a": (8.85, 3.48, 3.85, 2.15, 0.0, (0.4, 0.45)),
        "!!photo_f": (3.50, 7.60, 6.30, 3.50, 0.0, (0.5, 0.5)),  # Waits right below for Slide 8 grand zoom!
        "!!photo_b": (-4.50, 2.00, 3.85, 2.15, 0.0, (0.5, 0.45)),
        "!!photo_c": (13.80, 2.00, 3.85, 2.15, 0.0, (0.5, 0.45)),
    })

    place_hero_ornaments(s7, {
        "!!orn_drum": (10.00, -0.80, 4.00, 4.00, 270.0),
        "!!orn_star": (0.65, 0.35, 1.00, 1.00, 0.0),
        "!!orn_lotus": (5.52, 1.65, 2.30, 0.65, 0.0),
        "!!orn_seal": (11.65, 0.35, 1.00, 1.00, -6.0),
        "!!orn_dove": (10.45, 0.40, 1.00, 0.80, -4.0),
        "!!orn_laurel": (1.75, 0.35, 0.95, 0.95, 0.0),
        "!!orn_filigree_tl": (0.18, 0.18, 0.95, 0.95, 0.0),
        "!!orn_filigree_br": (12.20, 5.95, 0.95, 0.95, 180.0),
        "!!orn_dove_2": (2.95, 0.42, 0.95, 0.76, 6.0),
        "!!orn_flag": (11.65, 5.65, 1.10, 0.85, 0.0),
        "!!orn_embers_1": (0.40, 1.80, 6.00, 4.80, 0.0),
        "!!orn_embers_2": (6.80, 1.80, 6.00, 4.80, 0.0),
    })
    place_rails(s7, {
        "!!rail_1": (0.65, 2.25, 3.85, 0.05, 0.0),
        "!!rail_2": (4.75, 2.25, 3.85, 0.05, 0.0),
        "!!rail_3": (8.85, 2.25, 3.85, 0.05, 0.0),
        "!!rail_4": (0.65, 6.70, 12.05, 0.025, 0.0),
    }, True)
    add_cinema_embers_and_timeline(s7, 7, True)

    add_text(s7, "!!title_main", 1.80, 0.30, 9.73, 0.88, "ĐẠI THẮNG MÙA XUÂN 1975",
             font_name="Impact", size_pt=46, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_text(s7, "!!title_sub", 1.80, 1.18, 9.73, 0.54, "Thần tốc  •  Táo bạo  •  Bất ngờ  •  Chắc thắng",
             font_name="Segoe Script", size_pt=18, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

    campaigns = [
        ("01", "CHIẾN DỊCH TÂY NGUYÊN", "4/3 – 24/3/1975", "Giải phóng Buôn Ma Thuột, mở toang cánh cửa tiến về đồng bằng."),
        ("02", "HUẾ – ĐÀ NẴNG", "21/3 – 29/3/1975", "Đập tan tuyến phòng thủ miền Trung chỉ trong chưa đầy 10 ngày."),
        ("03", "CHIẾN DỊCH HỒ CHÍ MINH", "26/4 – 30/4/1975", "Xe tăng tiến vào Dinh Độc Lập, giải phóng hoàn toàn miền Nam."),
    ]
    for i, (num, cname, dates, desc) in enumerate(campaigns):
        cx = 0.65 + i * 4.10
        add_text(s7, f"!!camp_n_{i}", cx, 2.38, 1.00, 0.55, num,
                 font_name="Impact", size_pt=30, color=GOLD_YELLOW)
        add_text(s7, f"!!camp_d_{i}", cx + 1.00, 2.48, 2.85, 0.40, dates,
                 font_name="Segoe UI", size_pt=13, color=CREAM_TEXT, bold=True, align=PP_ALIGN.RIGHT)
        add_text(s7, f"!!camp_t_{i}", cx, 2.96, 3.85, 0.45, cname,
                 font_name="Palatino Linotype", size_pt=16.5, color=WHITE, bold=True)
        add_text(s7, f"!!camp_b_{i}", cx, 5.75, 3.85, 0.90, desc,
                 font_name="Segoe UI", size_pt=13.5, color=WHITE)
    add_footer(s7, "Nguồn: Tư liệu Tổng tiến công và nổi dậy Mùa Xuân 1975 & Thông tấn xã Việt Nam.", 7, total)

    # ==================================================================
    # SLIDE 8: GRAND FINALE — PHOTO_F BLOOMS FULL-BLEED + 315° MANDALA!
    # ==================================================================
    s8 = prs.slides.add_slide(blank)
    set_morph_transition(s8, dur_ms=1550)
    s8.background.fill.solid()
    s8.background.fill.fore_color.rgb = DEEP_CRIMSON

    # !!photo_f zooms from bottom into full-bleed 13.333 x 7.10" (native crop)!
    place_photos_native(s8, {
        "!!photo_f": (0.0, 0.0, 13.333, 7.10, 0.0, (0.5, 0.45)),
        "!!photo_d": (-4.50, 3.48, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_e": (4.75, -2.80, 3.85, 2.15, 0.0, (0.5, 0.5)),
        "!!photo_a": (13.80, 3.48, 3.85, 2.15, 0.0, (0.4, 0.45)),
        "!!photo_b": (-4.50, 1.00, 3.85, 2.15, 0.0, (0.5, 0.45)),
        "!!photo_c": (13.80, 1.00, 3.85, 2.15, 0.0, (0.5, 0.45)),
    })

    # Translucent crimson cinema scrim over !!photo_f
    add_box(s8, "!!curtain_crimson", MSO_SHAPE.RECTANGLE, 0.0, 0.0, 13.333, 7.10, DEEP_CRIMSON, alpha_pct=70)
    add_box(s8, "!!circle_wipe", MSO_SHAPE.OVAL, 3.66, 0.55, 6.00, 6.00, CRIMSON, alpha_pct=35)
    add_box(s8, "!!curtain_white", MSO_SHAPE.RECTANGLE, -13.60, 0.0, 13.333, 7.10, WHITE, alpha_pct=100)

    add_text(s8, "!!parallax_year", 1.20, 1.35, 10.93, 3.60, "1975",
             font_name="Impact", size_pt=210, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_box(s8, "!!year_dimmer", MSO_SHAPE.RECTANGLE, 1.20, 1.35, 10.93, 3.60, DEEP_CRIMSON, alpha_pct=78)

    place_hero_ornaments(s8, {
        "!!orn_drum": (4.66, 1.35, 4.00, 4.00, 315.0),
        "!!orn_star": (6.06, 0.65, 1.20, 1.20, 0.0),
        "!!orn_lotus": (5.36, 3.25, 2.60, 0.76, 0.0),
        "!!orn_seal": (6.06, 5.38, 1.15, 1.15, 0.0),
        "!!orn_dove": (1.60, 1.15, 1.45, 1.15, -10.0),
        "!!orn_laurel": (10.25, 1.15, 1.35, 1.35, 10.0),
        "!!orn_filigree_tl": (0.22, 0.22, 1.20, 1.20, 0.0),
        "!!orn_filigree_br": (11.90, 5.68, 1.20, 1.20, 180.0),
        "!!orn_dove_2": (10.15, 4.55, 1.35, 1.08, 8.0),
        "!!orn_flag": (1.65, 4.55, 1.45, 1.12, 0.0),
        "!!orn_embers_1": (0.20, 0.80, 6.20, 5.80, 0.0),
        "!!orn_embers_2": (6.80, 0.80, 6.20, 5.80, 0.0),
    })
    place_rails(s8, {
        "!!rail_1": (4.66, 3.85, 4.00, 0.045, 0.0),
        "!!rail_2": (2.20, 1.90, 8.93, 0.025, 0.0),
        "!!rail_3": (2.20, 5.30, 8.93, 0.025, 0.0),
        "!!rail_4": (0.22, 6.75, 3.80, 0.025, 0.0),
    }, True)
    add_cinema_embers_and_timeline(s8, 8, True)

    add_text(s8, "!!title_main", 1.20, 1.95, 10.93, 1.35, "XIN CẢM ƠN",
             font_name="Impact", size_pt=72, color=GOLD_YELLOW, bold=True, align=PP_ALIGN.CENTER)
    add_text(s8, "!!title_sub", 1.20, 4.00, 10.93, 0.75, "Non sông thu về một mối  —  30/4/1975",
             font_name="Segoe Script", size_pt=25, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_text(s8, "!!close_sub", 1.20, 4.78, 10.93, 0.55, "Độc lập  •  Tự do  •  Thống nhất",
             font_name="Palatino Linotype", size_pt=19, color=CREAM_TEXT, bold=True, align=PP_ALIGN.CENTER)
    add_footer(s8, "Nguồn: Nghị quyết Đại hội IV (1976) & Bảo tàng Lịch sử Quốc gia Việt Nam.", 8, total)

    os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
    prs.save(out_pptx)
    print(f"Built V5 Live Motion (Animated GIFs + Pro Morph) PPTX -> {out_pptx}")


if __name__ == "__main__":
    build_v4_pro_morph(r"c:\Users\Admin\Downloads\ppt\Khang_Chien_Chong_My_V5_LiveMotion.pptx")

