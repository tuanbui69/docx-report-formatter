# docx-report-formatter

Bộ skill và công cụ Python chuyên **chuẩn hóa và định dạng lại tài liệu Microsoft Word (`.docx`) có sẵn** — thiết kế để dùng chung trên cả **AI Agent cục bộ** (Antigravity, Claude Code, Codex, Cursor) lẫn **các AI bản web** (Gemini Web, ChatGPT Web, Claude Web).

---

## 1. Tính năng chính

- **Phân tích cấu trúc nhanh (`--inspect`):** Đọc số section, hướng trang, font chữ đang dùng, số Heading, bảng, ảnh, trạng thái Header/Footer và phát hiện lỗi tràn lề/giãn chữ.
- **Chuẩn hóa toàn diện file `.docx` có sẵn ([format_docx.py](./scripts/format_docx.py)):**
  - Mặc định lưu sang file mới (`<ten>_formatted.docx`) để giữ nguyên bản gốc (tự chuyển sang `/mnt/user-data/outputs/` nếu thư mục upload chỉ đọc trên AI Web; hỗ trợ `--in-place` nếu muốn ghi đè).
  - Chuẩn hóa khổ A4 và lề trang, **giữ nguyên hướng trang Ngang (Landscape)** nếu tài liệu có section ngang.
  - Đồng bộ đủ 4 vùng font Unicode (`ascii`, `hAnsi`, `cs`, `eastAsia`) và xóa theme font ẩn; giữ nguyên font monospace cho mã nguồn.
  - Tự tạo Style `Heading 1/2/3` nếu file nguồn thiếu (Google Docs, WPS, LibreOffice, PDF->Word) và nâng cấp tiêu đề gõ tay in đậm; **bảo vệ trang bìa & style `Title`/`Subtitle`**.
  - Bảo vệ thụt lề treo của danh sách Word (`w:numPr`), tách ngắt dòng mềm (`\n`, `<w:br/>`) trong đoạn văn căn đều (`JUSTIFY`), thu nhỏ ảnh tràn lề giữ nguyên tỷ lệ.
  - Định dạng lại bảng dữ liệu khớp bề rộng vùng in của từng section (`tblHeader`, `cantSplit`, căn lề cột `STT`/số), bảo toàn bảng dàn trang không viền và hộp 1x1.
  - Kiểm soát Header/Footer linh hoạt (`auto`, `--keep-hf`, `--no-header`, `--no-footer`) và tự động kiểm tra cấu trúc (`audit`) sau khi lưu.
- **Động cơ dự phòng Python thuần ([stdlib_fallback.py](./scripts/stdlib_fallback.py)):** Tự động kích hoạt khi sandbox thiếu `python-docx` (chỉ dùng `zipfile` + `xml.etree.ElementTree`).
- **Đóng gói & cài đặt đa nền tảng:**
  - [package_skill.py](./scripts/package_skill.py): xuất đồng thời **gói AI Web** (5 file phẳng + `.zip`) và **gói AI Agent** (`SKILL.md` + `scripts/` + `references/` + `.zip`).
  - [install_skill.py](./scripts/install_skill.py): cài đặt / đồng bộ sạch skill vào thư mục của các AI Agent trên máy hoặc vào dự án.

---

## 2. Cấu trúc thư mục

```text
docx-report-formatter/
├── SKILL.md                              # Hướng dẫn chuẩn cho AI Agent & AI bản web
├── scripts/
│   ├── format_docx.py                    # Script chính (--inspect, định dạng, audit, --pdf)
│   ├── docx_helpers.py                   # Thư viện thao tác OOXML qua python-docx
│   ├── report_presets.py                 # Quy chuẩn vn-standard & bộ ghi đè tùy biến
│   ├── stdlib_fallback.py                # Động cơ dự phòng thuần Python (0 phụ thuộc)
│   ├── package_skill.py                  # Đóng gói phân phối cho AI Web & AI Agent
│   ├── install_skill.py                  # Cài đặt / đồng bộ vào các AI Agent cục bộ
│   ├── package_gemini_web.py             # Wrapper tương thích ngược
│   └── reformat_report.py                # Wrapper tương thích ngược
├── references/
│   └── vietnam-report-standards.md       # Thông số chuẩn vn-standard & quy tắc bảo toàn
├── tests/
│   └── test_formatter.py                 # Bộ kiểm thử tự động
├── pyproject.toml
└── README.md
```

---

## 3. Quy chuẩn `vn-standard` & Cờ Tùy Biến

| Preset | Mục đích | Khổ & Lề (T / B / L / R) | Bề rộng in (Dọc) | Font & Cỡ chữ |
| :--- | :--- | :--- | :---: | :--- |
| `vn-standard` *(duy nhất)* | Báo cáo kỹ thuật, đồ án, luận văn, tài liệu Việt Nam | A4 (`2.0 / 2.0 / 3.0 / 2.0 cm`) | `16.0 cm` | `Times New Roman`, `13 pt`, Navy `#002060` |

Có thể ghi đè bất kỳ thông số nào qua CLI khi cần:
`--font`, `--font-body`, `--font-heading`, `--size`, `--line-spacing`, `--space-after`, `--margins "T,B,L,R"`, `--align justify|left`, `--indent`, `--no-h1-uppercase`, `--no-h1-border`, `--monochrome`, `--keep-hf`, `--no-header`, `--no-footer`, `--pdf`.

---

## 4. Hướng dẫn cài đặt & sử dụng

### A. Dùng cho AI Agent (Antigravity, Claude Code, Codex, Cursor)
Cài đặt/đồng bộ tự động vào các thư mục skill đã phát hiện trên máy:
```powershell
py -3 "scripts/install_skill.py" --target detected
```
Hoặc cài cho một Agent cụ thể / phạm vi dự án:
```powershell
# Antigravity (~/.gemini/config/skills/docx-report-formatter)
py -3 "scripts/install_skill.py" --target antigravity

# Claude Code (~/.claude/skills/docx-report-formatter) hoặc Codex (~/.codex/skills/docx-report-formatter)
py -3 "scripts/install_skill.py" --target claude
py -3 "scripts/install_skill.py" --target codex

# Phạm vi dự án (.agents/skills/docx-report-formatter)
py -3 "scripts/install_skill.py" --project "D:\DuAnCuaToi"
```

### B. Dùng cho các AI bản web (Gemini Web, ChatGPT Web, Claude Web)
1. Chạy lệnh đóng gói để sinh các gói sạch tại `dist/`:
   ```powershell
   py -3 "scripts/package_skill.py"
   ```
   - **Gemini Web / ChatGPT Web:** Đính kèm thư mục phẳng `dist/web/docx-report-formatter/` (5 file phẳng) hoặc file nén `dist/docx-report-formatter-web.zip` cùng file `.docx` cần định dạng.
   - **Claude Web (Custom Skill hoặc chat):** Tải lên `dist/docx-report-formatter-agent.zip` (hoặc 5 file phẳng từ `dist/web/docx-report-formatter/`) kèm file `.docx`.
2. Nhắn yêu cầu định dạng (ví dụ: *"Định dạng lại file này giúp tôi"* hoặc *"Định dạng theo Arial 12pt, lề 2cm, giữ nguyên header cũ"*), AI sẽ đọc [SKILL.md](./SKILL.md), chạy `--inspect` rồi xuất file `<ten>_formatted.docx` cho bạn tải về.

### C. Chạy trực tiếp qua CLI & Kiểm thử
```powershell
# Phân tích nhanh file .docx
py -3 "scripts/format_docx.py" "tai_lieu.docx" --inspect

# Định dạng theo quy chuẩn vn-standard + tự động kiểm tra cấu trúc
py -3 "scripts/format_docx.py" "tai_lieu.docx"

# Định dạng tùy biến và xuất thêm PDF (nếu có Word hoặc LibreOffice)
py -3 "scripts/format_docx.py" "tai_lieu.docx" --font "Arial" --size 12 --margins "2,2,2.5,2" --pdf

# Chạy toàn bộ kiểm thử tự động
py -3 "tests/test_formatter.py"
```
