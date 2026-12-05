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

See the root skill documentation and scripts at `../../../SKILL.md`, `../../../scripts/`, and `../../../assets/catalog.json`.

## Quick Commands (run from repository root)

1. Search 3,221+ assets:
   `python scripts/asset_catalog.py --query "school" --limit 20`
2. Render SVGs to die-cut sticker PNGs:
   `python scripts/render_assets.py --ids rc_char_boy_waving om_1f392 --sticker`
3. Build `.pptx` from JSON spec (with any of the 15 visual themes):
   `python scripts/build_deck.py examples/school-violence-demo.json --theme historical-epic --out demo.pptx`
   List all 15 themes: `python scripts/build_deck.py --list-themes`
4. Verify OpenXML Morph, 6x6 rule, white footers, and render previews:
   `python scripts/verify_deck.py demo.pptx --preview-dir previews`
5. Generate looping transparent animated GIF motion assets (`assets/animated-motion/`) & Cinema Pro Morph decks:
   `python scripts/make_live_motion_assets.py`
   See `scripts/build_cinema_morph.py` for Native Crop Pan & Zoom + Liquid Curtain Wipes + Live Animated GIFs.
