# PowerPoint Retro Classroom & Morph AI Skill

Bộ **AI Agent Skill + Kho 3.221+ Tài nguyên Đồ họa Vector (SVG)** chuyên tạo bài thuyết trình PowerPoint (`.pptx`) đa chủ đề (**Cây cối – Lịch sử – Văn học – Địa lý – Khoa học STEM – 3D Isometric – 2D Sơ đồ – Con người Tương tác – Kỹ năng sống**) theo phong cách **Minh họa Lớp học Canva (Retro Classroom / Neo-Brutalist)** kết hợp hiệu ứng chuyển cảnh **Morph (`p159:morph` `byObject`)**, **biểu đồ cột chỉnh sửa trực tiếp**, **quy tắc 6×6 ít chữ**, và **dải nguồn chữ trắng độ tương phản cao**.

![Multi-Topic Vector Showcase](assets/previews/topics_showcase.png)

![3D, 2D & People Interactions Showcase](assets/previews/3d_2d_people_showcase.png)

![15 Visual Themes Showcase](assets/previews/themes_showcase.png)

![Cinema Pro Morph & Live Motion Showcase](assets/previews/cinema_live_motion_grid.png)

![Demo 15 Slide Preview](assets/previews/demo_15_slides_grid.png)

---

## Điểm nổi bật của Skill

- **3.221+ Tài nguyên Đồ họa SVG chia thành 26 nhóm chủ đề (có nguồn gốc & bản quyền rõ ràng)** trong `assets/catalog.json`:
  - **1.371 minh họa tự thiết kế** (`assets/classroom-custom/`, giấy phép **MIT**), bao gồm:
    - **321 SVG Retro Classroom đa chủ đề** (cây cối, lịch sử, văn học, địa lý, khoa học STEM, nhân vật, ruy-băng, nhãn số)
    - **350 SVG 3D Isometric & Khối nổi** (`3d-isometric/`): khối lập phương, trụ, kim tự tháp, biểu đồ cột 3D, khiên bảo vệ, tên lửa, não bộ, cúp, kim cương 3D
    - **350 SVG 2D Flat & Sơ đồ trực quan** (`2d-flat-pack/`): sơ đồ Venn, phễu, timeline, mindmap, đồng hồ đo, huy hiệu, thẻ giao diện
    - **350 SVG Con người Tương tác** (`people-interactions/`): bắt tay, đập tay, an ủi bạn buồn, nâng đỡ, đọc sách chung, thầy cô hướng dẫn, bảo vệ bạn, lên tiếng, làm việc nhóm 3 người
    - **Cây cối & Sinh thái** (`botany-trees/` — 24 SVG): cây cổ thụ, cây thông, cây dừa, lũy tre Việt Nam, hoa sen, hoa hướng dương, đào xuân, tulip, mầm cây, quang hợp, bộ rễ...
    - **Lịch sử & Văn hóa** (`history-culture/` — 24 SVG): Trống đồng Đông Sơn, Khuê Văn Các, nón lá, cuộn sử liệu, đồng hồ cát, thành cổ, kim tự tháp, cột Hy Lạp, thuyền buồm, đuốc, bút lông...
    - **Văn học & Nghệ thuật** (`literature-arts/` — 23 SVG): sách mở tỏa sáng, bút máy, mặt nạ kịch, bảng pha màu, ghi-ta, vĩ cầm, máy đánh chữ, đèn bàn, tách trà, dấu trích dẫn...
    - **Địa lý & Thế giới** (`geography-world/` — 25 SVG): dãy núi tuyết, núi lửa, đảo nhiệt đới, hải đăng, khinh khí cầu, sa mạc, sông thung lũng, bản đồ châu lục, cấu tạo Trái Đất, thời tiết...
    - **Khoa học STEM, Toán & Công nghệ** (`science-stem/` — 30 SVG): kính hiển vi, bình tam giác, ống nghiệm, nguyên tử, chuỗi DNA, nam châm, lăng kính cầu vồng, tên lửa, Sao Thổ, kính thiên văn, robot AI, vi mạch, khối 3D, số Pi...
    - **Huy hiệu & Ký hiệu lớp học** (`characters/`, `scenes-props/`, `ribbons-frames/`, `arrows-diagrams/`, `badges-numbers/`, `topic-badges/` — 195 SVG).
  - **1.850 biểu tượng nét mực phẳng OpenMoji 15.0.0** (`assets/stickers-openmoji/`, giấy phép **CC-BY-SA 4.0**) phân loại theo 12 nhóm (`botany-nature`, `history-culture`, `literature-arts`, `geography-places`, `science-tech`, `education-office`, `people-society`, `emotions-expressions`, `health-safety`, `sports-awards`, `food-daily`, `symbols-arrows`).
  - **24 PNG lõi dựng sẵn** (`assets/pre-rendered-core/`) dùng ngay không cần cài thêm công cụ.
- **100% Hiệu ứng Morph OpenXML chuẩn (`p159:morph` `option="byObject"`)**:
  - Hỗ trợ chuỗi **"Múa Morph" mở đầu tự động chuyển tiếp** (`advTm="1800"`), tự động gán tiền tố khớp nối `!!...`, và kèm thẻ `<mc:Fallback>` dạng `Fade` cho trình xem cũ.
- **Biểu đồ Thống kê Gốc (Native Editable Chart)**:
  - Nhúng `COLUMN_CLUSTERED` chỉnh sửa trực tiếp trong PowerPoint/Excel với bảng màu đồng bộ và nhãn dữ liệu `%`.
- **Kiểm định Tự động (`scripts/verify_deck.py`)**:
  - Tự động kiểm tra schema OpenXML Morph, số lượng actor khớp `!!...` giữa các slide liên tiếp, quy tắc `≤ 6 hàng × ≤ 6 chữ`, phát hiện đè chữ, xác nhận màu chữ nguồn trắng `#FFFFFF` và kết xuất ảnh PNG kiểm tra.

---

## Cài đặt cho AI Agent (Antigravity / Claude Code / Cursor / Codex)

### 1. Clone repository & cài phụ thuộc Python
```bash
git clone https://github.com/Mnhatrealz/powerpoint-skill-.git
cd powerpoint-skill-
pip install python-pptx Pillow lxml
# Tùy chọn (để render thêm 1.135 SVG thành PNG/Sticker bế nổi):
pip install playwright && playwright install chromium
```

### 2. Dùng làm Skill trong AI Agent
- **Antigravity:** Copy hoặc clone thư mục này vào `.agents/skills/powerpoint-retro-morph/` của workspace (hoặc `~/.gemini/config/skills/powerpoint-retro-morph/` để dùng toàn cục). File `.agents/skills/powerpoint-retro-morph/SKILL.md` và `SKILL.md` gốc đã cấu hình sẵn YAML frontmatter.
- **Claude Code / Codex / Cursor:** Trỏ agent tới `SKILL.md` ở thư mục gốc repo.

---

## Hướng dẫn Sử dụng Nhanh (CLI)

### Tìm kiếm trong kho 1.135+ tài nguyên
```bash
python scripts/asset_catalog.py --stats
python scripts/asset_catalog.py --query "school shield book" --limit 15
python scripts/asset_catalog.py --category classroom-characters
```

### Render bất kỳ SVG nào sang PNG hoặc Sticker bế nổi Canva
```bash
python scripts/render_assets.py --ids rc_char_girl_shield om_1f392 om_1f4da --sticker
```

### Dựng bài thuyết trình `.pptx` từ kịch bản JSON
```bash
python scripts/build_deck.py examples/school-violence-demo.json --out Bao_Luc_Hoc_Duong_Demo.pptx
```

### Kiểm định OpenXML Morph, quy tắc 6×6 & xuất ảnh xem trước
```bash
python scripts/verify_deck.py Bao_Luc_Hoc_Duong_Demo.pptx --preview-dir previews_out
```

---

## Cấu trúc Thư mục

```text
powerpoint-skill-/
├── SKILL.md                               # Đặc tả chính cho AI Agent
├── .agents/skills/powerpoint-retro-morph/ # Tự động nhận diện trong Antigravity
├── assets/
│   ├── catalog.json                       # Chỉ mục 1.135+ tài nguyên (tags, source, license)
│   ├── classroom-custom/                  # 135 SVG minh họa Retro Classroom tự vẽ (MIT)
│   ├── stickers-openmoji/                 # 1.000 SVG OpenMoji 15.0.0 chọn lọc (CC-BY-SA 4.0)
│   ├── pre-rendered-core/                 # 24 PNG đạo cụ & sticker sẵn dùng
│   └── previews/                          # Ảnh xem trước demo
├── scripts/
│   ├── asset_catalog.py                   # Tìm kiếm kho tài nguyên
│   ├── render_assets.py                   # Chuyển SVG -> PNG / Die-cut Sticker
│   ├── build_deck.py                      # Engine tạo PPTX Morph + Biểu đồ + Polaroid
│   └── verify_deck.py                     # Kiểm định tự động OpenXML + 6x6 + Visual Preview
├── references/
│   ├── design-system-retro-classroom.md   # Hệ màu, font chữ, quy tắc hòa sắc
│   └── morph-openxml-spec.md              # Đặc tả XML p159:morph và thứ tự thẻ p:sld
└── examples/
    └── school-violence-demo.json          # Kịch bản JSON mẫu 15 slide
```

---

## Bản quyền & Nguồn Dữ liệu
- Mã nguồn Python, tài liệu và **1.371 SVG tự thiết kế** (`assets/classroom-custom/`): Giấy phép **MIT**.
- **1.850 biểu tượng vector** (`assets/stickers-openmoji/`): Dự án **OpenMoji 15.0.0** (Giấy phép **CC-BY-SA 4.0**, https://openmoji.org).
- **Ảnh minh họa demo** (nếu dùng ảnh thực tế Pexels): Nguồn Pexels Free License.
