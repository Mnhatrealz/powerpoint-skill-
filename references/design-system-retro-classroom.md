# Design System: Retro Classroom / Neo-Brutalist Canva Style

## 1. Color Tokens

| Token | Hex | RGB | Usage |
|---|---|---|---|
| `CREAM` | `#FCF6EA` | `(252, 246, 234)` | Slide canvas, whiteboard face, Polaroid card, sticker rim |
| `WALL_ORANGE` | `#E78247` | `(231, 130, 71)` | Split wall panel (intro/problems/sources) |
| `WALL_BLUE` | `#6EAED8` | `(110, 174, 216)` | Split wall panel (definitions/data/action) |
| `WALL_SAGE` | `#82B98B` | `(130, 185, 139)` | Split wall panel (solutions/hope pivot) |
| `FLOOR_TAN` | `#DE9F68` | `(222, 159, 104)` | Continuous ground strip (`y=6.18"`, `h=1.32"`) |
| `RIBBON_ORANGE` | `#F9A836` | `(249, 168, 54)` | Primary tilted title ribbon, highlight card, masking tape |
| `RIBBON_BEIGE` | `#E8C79A` | `(232, 199, 154)` | Secondary tilted title ribbon, warm card |
| `BOARD_FRAME` | `#D85C3E` | `(216, 92, 62)` | Whiteboard outer frame, primary chart bar, KPI accent |
| `INK` | `#231F20` | `(35, 31, 32)` | All 1.5pt borders, hard offset shadows (`+0.06..0.07"`), primary text |
| `FOOTER_BAR_BG` | `#2B211A` | `(43, 33, 26)` | High-contrast footer strip (`y=7.02"`, `h=0.48"`) |
| `WHITE` | `#FFFFFF` | `(255, 255, 255)` | High-visibility source citation & page number text |

## 2. Typography

- **Display / Ribbon Titles / Big KPI Numbers**: `Cambria` Bold (full Vietnamese diacritic support, editorial storybook warmth).
- **Body / Bullets / Chart Axis**: `Segoe UI` Bold / Semibold.
- **Footer Source**: `Segoe UI` Bold `10pt` `#FFFFFF` on `#2B211A`.

## 3. Photo Harmonization (Polaroid Rule)

Never drop raw unstyled photos onto a flat vector classroom slide. Apply warm brightness/tint (`#FCF0DA` blend ~9%), place inside a `#FCF6EA` Polaroid border with `#231F20` ink outline + offset hard shadow, and paste a tilted `#F9A836` tape strip across the top edge.
