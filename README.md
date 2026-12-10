# docx-report-formatter

Thư mục skill chuẩn Antigravity và bộ công cụ Python giúp **tạo mới**, **chuẩn hóa** và **kiểm tra xuất bản** báo cáo Microsoft Word (`.docx`) cho báo cáo kỹ thuật, đồ án, chuyên đề và văn bản hành chính tại Việt Nam.

---

## 1. Tính năng chính

- **Tạo báo cáo `.docx` mới từ Markdown hoặc JSON** ([build_report.py](./scripts/build_report.py)):
  - Dựng trang bìa riêng theo từng preset (viền kép cổ điển, dải màu hiện đại, hoặc khối Quốc hiệu & Tiêu ngữ Nghị định 30/2020/NĐ-CP) và tách section nội dung đánh số lại từ `1`.
  - Chèn Mục lục tự động (`TOC` 3 cấp `Heading 1–3`) và bật `w:updateFields` để tự động cập nhật số trang.
  - Tự đánh số phân cấp `1.`, `1.1.`, `1.1.1.` thông minh (không đánh số trùng nếu tiêu đề đã có sẵn số hoặc `Chương`/`Phần`).
  - Hỗ trợ định dạng nội dòng (`**đậm**`, `*nghiêng*`, `` `code` ``, `[text](url)`), danh sách nhiều cấp không dùng `\n`, bảng tự chia độ rộng cột khớp vùng in và lặp dòng tiêu đề (`tblHeader`), ảnh tự co giãn kèm chú thích (`Hình X.` / `Bảng X.`), hộp thông báo (`NOTE`, `TIP`, `WARNING`, `CAUTION`, `IMPORTANT`), khối mã nguồn monospace (`Consolas`) và bảng chữ ký 2 cột.
- **Chuẩn hóa file `.docx` đã có sẵn** ([reformat_report.py](./scripts/reformat_report.py)):
  - Mặc định lưu sang file mới (`<ten>_formatted.docx`) để giữ nguyên bản gốc (hỗ trợ `--in-place` nếu muốn ghi đè).
  - Chuẩn hóa khổ A4, lề trang và đồng bộ đủ 4 vùng font Unicode (`ascii`, `hAnsi`, `cs`, `eastAsia`); bảo toàn font monospace cho code và cỡ chữ lớn căn giữa (`>= 14 pt`) trên trang bìa.
  - Tự nâng cấp tiêu đề gõ tay in đậm lên `Heading 1/2/3` kèm `keep_with_next`.
  - Tách ngắt dòng mềm (`\n`, `<w:br/>`) bên trong đoạn văn căn đều (`JUSTIFY`) để chống lỗi kéo dãn chữ; thu nhỏ ảnh tràn lề giữ nguyên tỷ lệ; định dạng lại bảng dữ liệu vừa vùng in (`tblHeader`, `cantSplit`, căn lề cột `STT`/số) trong khi bảo toàn bảng dàn trang không viền và hộp 1x1.
  - Chuẩn hóa chú thích `Hình X.` / `Bảng X.` và Header/Footer động (`Trang X / Y`).
- **Kiểm tra cấu trúc & xuất PDF xác minh** ([export_and_verify.py](./scripts/export_and_verify.py)):
  - Kiểm tra tự động file `.docx` (tràn bảng, tràn ảnh, đoạn `JUSTIFY` còn sót ngắt dòng mềm).
  - Cập nhật `TablesOfContents` & `Fields` rồi xuất PDF vector qua Microsoft Word COM trên Windows (hoặc fallback sang LibreOffice headless).
  - Kiểm tra tổng số trang, trang trắng và tóm tắt đầu mỗi trang PDF khi có `pypdf`.

---

## 2. Cấu trúc thư mục hiện tại

```text
docx-report-formatter/
├── SKILL.md                              # Hướng dẫn kích hoạt & thực thi skill
├── scripts/                              # Bộ script Python xử lý và kiểm tra
│   ├── report_presets.py                 # 3 preset: vn-standard, modern, vn-admin
│   ├── docx_helpers.py                   # Thư viện thao tác OOXML chuẩn schema
│   ├── build_report.py                   # Tạo báo cáo mới từ .md hoặc .json
│   ├── reformat_report.py                # Chuẩn hóa file .docx có sẵn
│   └── export_and_verify.py              # Kiểm tra cấu trúc, cập nhật TOC & xuất PDF
├── examples/                             # Dữ liệu mẫu đầu vào hoàn chỉnh
│   ├── sample_technical_report.md        # Mẫu báo cáo kỹ thuật tiếng Việt (vn-standard)
│   └── sample_report_config.json         # Mẫu báo cáo JSON (modern)
├── resources/                            # Khung mẫu trống sẵn sàng sao chép
│   ├── report_frontmatter_template.md    # Khung Markdown + frontmatter
│   └── report_json_template.json         # Khung JSON cấu trúc
├── references/                           # Tài liệu quy chuẩn & cú pháp
│   ├── vietnam-report-standards.md       # Thông số chi tiết 3 preset & quy tắc dàn trang
│   └── markdown-report-syntax.md         # Cú pháp Markdown/frontmatter & schema JSON
├── tests/
│   └── test_formatter.py                 # Bộ kiểm thử tự động (5 test case)
├── pyproject.toml                        # Khai báo phụ thuộc dự án Python
├── README.md
└── .gitignore
```

### Liên kết nhanh
- **Skill & Tài liệu:** [SKILL.md](./SKILL.md) · [vietnam-report-standards.md](./references/vietnam-report-standards.md) · [markdown-report-syntax.md](./references/markdown-report-syntax.md)
- **Khung mẫu & Ví dụ:** [report_frontmatter_template.md](./resources/report_frontmatter_template.md) · [report_json_template.json](./resources/report_json_template.json) · [sample_technical_report.md](./examples/sample_technical_report.md) · [sample_report_config.json](./examples/sample_report_config.json)
- **Mã nguồn & Kiểm thử:** [report_presets.py](./scripts/report_presets.py) · [docx_helpers.py](./scripts/docx_helpers.py) · [build_report.py](./scripts/build_report.py) · [reformat_report.py](./scripts/reformat_report.py) · [export_and_verify.py](./scripts/export_and_verify.py) · [test_formatter.py](./tests/test_formatter.py) · [pyproject.toml](./pyproject.toml)

---

## 3. Các Preset hỗ trợ

| Preset | Mục đích | Khổ & Lề (T / B / L / R) | Bề rộng in | Font & Cỡ chữ |
| :--- | :--- | :--- | :---: | :--- |
| `vn-standard` *(mặc định)* | Báo cáo kỹ thuật, đồ án, chuyên đề tại Việt Nam | A4 (`2.0 / 2.0 / 3.0 / 2.0 cm`) | `16.0 cm` | `Times New Roman`, `13 pt`, Navy `#002060` |
| `modern` | Báo cáo kỹ thuật quốc tế, doanh nghiệp | A4 (`2.2 / 2.2 / 2.2 / 2.2 cm`) | `16.6 cm` | `Calibri`, `11 pt`, Classic Blue `#0F4C81` |
| `vn-admin` | Báo cáo hành chính chuẩn Nghị định 30/2020/NĐ-CP | A4 (`2.0 / 2.0 / 3.0 / 2.0 cm`) | `16.0 cm` | `Times New Roman`, `13.5 pt`, Quốc hiệu & Tiêu ngữ |

---

## 4. Yêu cầu môi trường

Theo [pyproject.toml](./pyproject.toml):
- **Python:** `>= 3.10` (trên Windows dùng `py -3` nếu lệnh `python` trỏ vào Microsoft Store alias).
- **Phụ thuộc bắt buộc:** `python-docx>=1.1.0`, `lxml>=5.0.0`.
- **Phụ thuộc tùy chọn (`verify`):** `pillow>=10.0.0` (giữ tỷ lệ kích thước ảnh gốc), `pypdf>=4.0.0` (kiểm tra số trang/trang trắng PDF).
- **Xuất PDF & cập nhật TOC:** Microsoft Word (qua COM trên Windows) hoặc LibreOffice (`soffice`).

---

## 5. Hướng dẫn sử dụng

### Tạo báo cáo mới từ Markdown hoặc JSON
```powershell
# Tạo từ Markdown kèm frontmatter
py -3 "scripts/build_report.py" "examples/sample_technical_report.md" -o "output/bao_cao_ky_thuat.docx" --preset vn-standard

# Tạo từ JSON cấu trúc
py -3 "scripts/build_report.py" "examples/sample_report_config.json" -o "output/modern_report.docx" --preset modern
```
Cờ tùy chọn: `--no-cover`, `--no-toc`, `--no-auto-number`.

### Chuẩn hóa file `.docx` có sẵn
```powershell
py -3 "scripts/reformat_report.py" "raw_report.docx" -o "output/formatted.docx" --preset vn-standard
```
Cờ tùy chọn: `--in-place`, `--no-detect-headings`, `--header-left "..."`, `--header-right "..."`, `--footer-left "..."`, `--skip-first-page-hf auto|always|never`.

### Kiểm tra cấu trúc, cập nhật Mục lục & xuất PDF
```powershell
py -3 "scripts/export_and_verify.py" "output/bao_cao_ky_thuat.docx"
```
Cờ tùy chọn: `--pdf "duong_dan.pdf"`, `--no-pdf` (chỉ kiểm tra cấu trúc `.docx`), `--no-update-docx`.

---

## 6. Kiểm thử & Cài đặt làm Skill

Chạy toàn bộ 5 kiểm thử tự động trong [test_formatter.py](./tests/test_formatter.py):
```powershell
py -3 "tests/test_formatter.py"
```

Để sử dụng như một **Antigravity Skill**:
- **Phạm vi dự án:** đặt bản sao các thư mục/tệp skill (`SKILL.md`, `scripts/`, `examples/`, `resources/`, `references/`) vào `.agents/skills/docx-report-formatter/` trong workspace dự án.
- **Phạm vi toàn cục:** đặt vào `~/.gemini/config/skills/docx-report-formatter/` (trên Windows là `C:\Users\<user>\.gemini\config\skills\docx-report-formatter\`).
