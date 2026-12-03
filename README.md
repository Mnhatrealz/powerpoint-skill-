# PowerPoint Retro Classroom & Morph AI Skill

Bộ **AI Agent Skill + Kho 1.135+ Tài nguyên Đồ họa Vector (SVG)** chuyên tạo bài thuyết trình PowerPoint (`.pptx`) phong cách **Minh họa Lớp học Canva (Retro Classroom / Neo-Brutalist)** kết hợp hiệu ứng chuyển cảnh **Morph (`p159:morph` `byObject`)**, **biểu đồ cột chỉnh sửa trực tiếp**, **quy tắc 6×6 ít chữ**, và **dải nguồn chữ trắng độ tương phản cao**.

![Demo 15 Slide Preview](assets/previews/demo_15_slides_grid.png)

---

## Điểm nổi bật của Skill

- **1.135+ Tài nguyên Đồ họa SVG có nguồn rõ ràng** (đã lập chỉ mục trong `assets/catalog.json`):
  - **135 minh họa Retro Classroom tự thiết kế** (`assets/classroom-custom/`): 16 nhân vật học sinh/giáo viên đa tư thế, 20 đạo cụ & bối cảnh lớp học, 24 băng tiêu đề nghiêng/bảng trắng/giấy nhớ/khung Polaroid, 30 mũi tên/biểu đồ mini/dấu hiệu vẽ tay, 45 huy hiệu số `01–12` và đáp án `A–D`.
  - **1.000 biểu tượng nét mực phẳng OpenMoji 15.0.0** (`assets/stickers-openmoji/`, giấy phép **CC-BY-SA 4.0**) chia thành 10 nhóm chủ đề: Giáo dục – Văn phòng, Con người – Cử chỉ, Cảm xúc, An toàn – Sức khỏe, Truyền thông – Công nghệ, Thiên nhiên, Giải thưởng – Hoạt động, Địa điểm, Mũi tên – Ký hiệu, Đồ vật.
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
- Mã nguồn Python, tài liệu và **135 SVG tự thiết kế** (`assets/classroom-custom/`): Giấy phép **MIT**.
- **1.000 biểu tượng vector** (`assets/stickers-openmoji/`): Dự án **OpenMoji 15.0.0** (Giấy phép **CC-BY-SA 4.0**, https://openmoji.org).
- **Ảnh minh họa demo** (nếu dùng ảnh thực tế Pexels): Nguồn Pexels Free License.
