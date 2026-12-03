# Subject Theme Guide (Cây cối – Lịch sử – Văn học – Địa lý – Khoa học)

Use this guide with `scripts/asset_catalog.py` and `scripts/build_deck.py` to match wall colors, illustration packs, and OpenMoji categories to any presentation topic.

| Chủ đề (Topic) | Tường gợi ý (Wall Palette) | Nhóm SVG tự vẽ (`assets/classroom-custom/`) | Nhóm OpenMoji (`assets/stickers-openmoji/`) |
|---|---|---|---|
| **Cây cối & Sinh thái** | `WALL_SAGE` (`#82B98B`) + `CREAM` | `botany-trees/` (cây cổ thụ, cây thông, hoa sen, hoa hướng dương, lũy tre, rễ cây, quang hợp) | `botany-nature/` |
| **Lịch sử & Di sản** | `WALL_ORANGE` (`#E78247`) + `RIBBON_BEIGE` | `history-culture/` (Trống đồng Đông Sơn, Khuê Văn Các, nón lá, cuộn giấy, đồng hồ cát, thành cổ, kim tự tháp) | `history-culture/` |
| **Văn học & Nghệ thuật** | `CREAM` (`#FCF6EA`) + `RIBBON_BEIGE` + `BOARD_FRAME` | `literature-arts/` (sách mở tỏa sáng, bút máy, mặt nạ kịch, bảng màu, ghi-ta, máy chữ, tách trà, đèn bàn) | `literature-arts/` |
| **Địa lý & Thế giới** | `WALL_BLUE` (`#6EAED8`) + `FLOOR_TAN` | `geography-world/` (dãy núi tuyết, núi lửa, đảo nhiệt đới, hải đăng, khinh khí cầu, sa mạc, bản đồ lục địa) | `geography-places/` |
| **Khoa học STEM & Công nghệ** | `WALL_BLUE` (`#6EAED8`) + `WALL_SAGE` | `science-stem/` (kính hiển vi, bình tam giác, nguyên tử, DNA, nam châm, lăng kính, tên lửa, Sao Thổ, robot AI) | `science-tech/` |
| **Kỹ năng sống & Xã hội** | `WALL_ORANGE` + `WALL_BLUE` + `WALL_SAGE` | `characters/`, `scenes-props/`, `badges-numbers/`, `arrows-diagrams/` | `people-society/`, `emotions-expressions/`, `health-safety/` |
| **3D Isometric & Khối nổi** | `WALL_BLUE` + `WALL_SAGE` + `CREAM` | `3d-isometric/` (350 khối lập phương, trụ, kim tự tháp, biểu đồ 3D, huy hiệu, khiên, tên lửa, não bộ, nhà, cây 3D) | `science-tech/`, `symbols-arrows/` |
| **2D Flat & Sơ đồ trực quan** | `CREAM` + `WALL_ORANGE` + `RIBBON_BEIGE` | `2d-flat-pack/` (350 sơ đồ Venn, phễu, timeline, kim tự tháp, đồng hồ đo, mindmap, thẻ UI, biểu tượng giáo dục) | `education-office/`, `symbols-arrows/` |
| **Con người Tương tác (Human Scenes)** | `WALL_SAGE` + `WALL_ORANGE` + `CREAM` | `people-interactions/` (350 cảnh bắt tay, đập tay, an ủi, nâng đỡ, đọc sách chung, thảo luận, thầy trò, bảo vệ, lên tiếng, nhóm 3 người) | `people-society/`, `emotions-expressions/` |

## Quick Search Commands

```bash
python scripts/asset_catalog.py --category classroom-3d-isometric
python scripts/asset_catalog.py --category classroom-2d-flat-pack
python scripts/asset_catalog.py --category classroom-people-interactions
python scripts/asset_catalog.py --category classroom-botany-trees
python scripts/asset_catalog.py --category classroom-history-culture
python scripts/asset_catalog.py --category classroom-literature-arts
python scripts/asset_catalog.py --category classroom-geography-world
python scripts/asset_catalog.py --category classroom-science-stem
python scripts/asset_catalog.py --query "3d shield handshake" --limit 15
```
