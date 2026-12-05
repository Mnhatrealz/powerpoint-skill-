---
name: powerpoint-retro-morph
description: >-
  Build polished, Canva-style Retro Classroom / Neo-Brutalist PowerPoint (.pptx) decks
  with native OpenXML Morph transitions (p159:morph), strict 6x6 slide readability,
  3,221+ sourced vector & sticker assets (Botany, History, Literature, Geography, Science STEM,
  3D Isometric, 2D Diagrams, People Interactions, Education, Health, Tech), Polaroid photo framing, editable native charts,
  and clear white-on-dark source footers. Use when the user asks to create or redesign
  a PowerPoint presentation across any school or research topic with Morph animations,
  illustrations, charts, and cited sources.
---

# PowerPoint Retro Classroom & Morph Skill

Design and generate high-craft `.pptx` presentations combining **Canva Retro Storybook / Neo-Brutalist Classroom** aesthetics with **true OpenXML `p159:morph` (`byObject`)** animations, **3,221+ indexed SVG illustrations & stickers**, **editable PowerPoint charts**, and **strict 6×6 copy discipline**.

## Core Rules (Always Enforce)

1. **Strict 6×6 Readability Rule**:
   - Title ribbons: `<= 6` words per ribbon.
   - Body lines per slide: `<= 6` lines/cards, and `<= 6` words per line (`len(line.split()) <= 6`).
   - Put deep explanations, legal quotes, and speaker scripts into **Speaker Notes**, never walls of text on slides.
2. **True OpenXML Morph Continuity (`p159:morph`)**:
   - Insert `<mc:AlternateContent>` containing `<p159:morph option="byObject"/>` immediately after `<p:clrMapOvr>` (respecting ISO/IEC 29500 `<p:sld>` child order).
   - Never duplicate a `!!...` shape name on the same slide.
   - Share **>= 7 `!!...` matching actor names** across every consecutive slide pair (`!!wall_panel`, `!!floor_strip`, `!!footer_bar`, `!!rib1`, `!!rib2`, `!!board_outer`, `!!card_*`, `!!photo_*`, `!!stk_*`).
   - For multi-scene automated intro dances (Slides 01 → 04), keep Slide 01 manual (`advClick="1"`), set `advTm="1800"` on intermediate dance slides (02, 03), and land cleanly on Slide 04 waiting for the speaker.
3. **Retro Classroom Visual System**:
   - Read [Design System Reference](./references/design-system-retro-classroom.md) for exact hex tokens (`#FCF6EA` cream, `#E78247` terracotta wall, `#6EAED8` sky wall, `#82B98B` sage wall, `#DE9F68` floor, `#F9A836` amber ribbon, `#231F20` ink strokes & hard shadows).
   - Real photographs must be color-graded warm and framed as **Polaroids with `#231F20` borders and orange masking tape** so they harmonize with vector props.
4. **High-Contrast White Source Footers**:
   - Always place a dark `#2B211A` footer bar (`y = 7.02"`, `h = 0.48"`) with `#FFFFFF` bold/semibold text (`10pt`) citing exact data & image sources on every slide.

## Workflow

1. **Discover & Select Assets (`3,221+` SVGs across 26 categories)**:
   - See [Subject Theme Guide](./references/subject-themes.md) for Botany/Trees, History/Culture, Literature/Arts, Geography/World, and Science STEM palettes.
   - Search the local catalog in [assets/catalog.json](./assets/catalog.json):
     ```bash
     python scripts/asset_catalog.py --stats
     python scripts/asset_catalog.py --query "school shield megaphone" --limit 20
     ```
2. **Render SVG Assets to PNG / Die-Cut Stickers**:
   - Pre-rendered core props live in `assets/pre-rendered-core/`.
   - Render any additional SVGs from `assets/` as crisp transparent PNGs or die-cut stickers (`#FCF6EA` rim + `#231F20` outline + hard shadow):
     ```bash
     python scripts/render_assets.py --ids rc_char_girl_shield om_1f392 om_1f4da --sticker
     ```
3. **Build the Presentation (`.pptx`) with 15 Visual Themes**:
   - Generate from a structured JSON deck specification (see [examples/school-violence-demo.json](./examples/school-violence-demo.json)) and choose any of the **15 built-in themes** (`retro-classroom`, `historical-epic`, `bento-dark`, `swiss-editorial`, `paper-scrapbook`, `cyber-hud`, `bauhaus-geo`, `pastel-kawaii`, `dark-luxury`, `newspaper-zine`, `chalkboard`, `botanical-herbarium`, `blueprint`, `comic-pop`, `japanese-wabisabi`):
     ```bash
     python scripts/build_deck.py --list-themes
     python scripts/build_deck.py examples/school-violence-demo.json --theme bento-dark --out output.pptx
     ```
   - Supports tilted/straight 2-tier ribbons, double-framed boards, KPI/content cards, Polaroid photos, native editable `COLUMN_CLUSTERED` charts, rotated floating stickers, and Speaker Notes.
   - **Cinema Pro Morph + Live Motion Engine** (`scripts/build_cinema_morph.py` & `scripts/make_live_motion_assets.py`): Full-bleed Canva editorial layouts with **Native Crop Pan & Zoom Morph**, **Liquid Curtain & Circle Wipes**, **3-Layer Parallax**, **Kinetic Timeline Ring**, **12 editorial ornaments** (`assets/editorial-ornaments/`), and **5 looping transparent animated GIFs** (`assets/animated-motion/`: spinning bronze drum, waving flag, flying peace doves, pulsing star crest, rising cinema sparks).
4. **Verify Automatically Before Delivery**:
   - Run the verification suite after every edit:
     ```bash
     python scripts/verify_deck.py output.pptx --preview-dir ./previews
     ```
   - Confirms OpenXML `<p159:morph>` schema placement, `>= 7` shared `!!` actors across consecutive slides, `<= 6` words/line & `<= 6` lines/slide, zero text overlap, white `#FFFFFF` footer contrast, and renders PNG previews for visual inspection.

## References

- [OpenXML Morph & Transition Spec](./references/morph-openxml-spec.md)
- [Retro Classroom Design System](./references/design-system-retro-classroom.md)
- [Subject Theme Guide (Botany, History, Literature, Geography, Science)](./references/subject-themes.md)
