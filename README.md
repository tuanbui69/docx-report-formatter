# docx-report-formatter (v1.0.0)

Bộ skill và công cụ Python chuyên **chuẩn hóa và định dạng tài liệu Microsoft Word (`.docx`) có sẵn** theo quy chuẩn Việt Nam (`vn-standard`) bám sát báo cáo mẫu — bảo toàn 100% văn bản gốc, chạy đối xứng trên cả **AI Agent cục bộ** (Antigravity, Claude Code, Codex, Cursor) lẫn **AI bản web** (Gemini Web, ChatGPT Web, Claude Web).

---

## 1. Điểm nổi bật của bản viết lại v1.0.0

- **Kiến trúc lõi dùng chung + 2 backend đối xứng (Dual-Engine Parity):**
  - Toàn bộ quy chuẩn (`report_spec.py`), phân tích & lập kế hoạch (`doc_analyzer.py`) và kiểm định/phân tích XML (`ooxml_audit.py`) được dùng chung 100%, không còn nhân đôi mã giữa `python-docx` và động cơ thuần Python.
  - `backend_docx.py` (`python-docx`/`lxml`) và `backend_stdlib.py` (thuần Python, 0 phụ thuộc ngoài) thực thi chung quy trình 7 bước và đều lưu file nguyên tử (atomic save qua tệp tạm).
- **Tương thích hoàn hảo Microsoft Word tiếng Việt (Canonical Style Registry):**
  - Tự động ánh xạ các `w:styleId` bản địa hóa (như `Binhthng`, `u1`–`u4`, `Mucluc1`–`3`, `Banghinhminhhoa`, `Tiu`, `Tiuphu`, `LiBang`) qua tên chuẩn `<w:name w:val="..."/>`.
- **Tự động tách Section an toàn & idempotent (`--auto-sections`):**
  - Giữ nguyên 100% ký tự văn bản gốc, đồng thời tự động chèn Section Break (`nextPage`) tách **Trang bìa** / **Tiền nội dung (`i, ii, iii`)** / **Nội dung chính (`1, 2, 3`)** trên file thực tế 1-section mà không tạo trang trắng (tắt bằng `--no-auto-sections`).
- **Chuẩn hóa bám sát & tinh chỉnh từ báo cáo mẫu:**
  - **Khổ A4 & lề chuẩn:** `2.0 - 2.0 - 3.0 - 2.0 cm` (bảo toàn trang Ngang `29.7 × 21.0 cm`, vùng in `24.7 cm`).
  - **Typography & Bảng màu cơ bản 4 màu:** `Times New Roman` (4 vùng Unicode, xóa `w:*Theme`, đồng bộ `sz`/`szCs`), `Consolas` cho mã nguồn; 4 màu `#000000`, `#808080`, `#F2F2F2`, `#FFFFFF` + trung hòa màu nổi.
  - **Heading 1–4 & Căn lề tiêu đề:** **Heading 1** (`15 pt` Bold `<w:caps/>`) và các mục lớn không đánh số (`MỤC LỤC`, `DANH MỤC...`, `LỜI CẢM ƠN`, `TÓM TẮT`, `KẾT LUẬN`, `TÀI LIỆU THAM KHẢO`, `PHỤ LỤC`...) **căn giữa** (`--h1-align center|left`) và tự sang trang mới (`<w:pageBreakBefore/>`); **Heading 2** (`13.5 pt` Bold), **Heading 3** (`13 pt` Bold Italic), **Heading 4** (`13 pt` Italic) căn trái. Nhận diện tiêu đề đa dạng (`Chương`, `Phần`, `I.`, `A.`, `1.`, `1.1.`, `1.1.1.`, `1.1.1.1.`).
  - **Mục lục phân cấp & Danh mục chữ đứng:** `TOC 1` thụt `0 cm` **in đậm IN HOA**; `TOC 2` `0.5 cm` đứng; `TOC 3` `1.0 cm` đứng (`TOC 4` `1.5 cm` khi tài liệu bật cấp 4); `TableofFigures` (Danh mục bảng/hình) **chữ đứng** (xóa nghiêng); luôn bật `<w:updateFields w:val="true"/>` trong `word/settings.xml`.
  - **Trang bìa, Bảng biểu & Hình ảnh:** Bảo vệ trang bìa, cân lề đối xứng cho khung viền `offsetFrom="page"`, neo địa điểm–thời gian sát đáy (`w:framePr`), tùy chọn `--cover-border` vẽ khung đôi `#000000`; bảng dữ liệu `11.5 pt`, header `#F2F2F2`, dữ liệu `#FFFFFF`, giữ `JUSTIFY` cột chữ, căn giữa STT, căn phải số, dọn `tcBorders` xung đột để viền `#808080` đủ 4 cạnh + lưới trong; co giãn ảnh tràn lề; tách `\n` trong `JUSTIFY`.
  - **Header/Footer, Đánh số trang & Xuất PDF:** Bảo toàn Header/Footer tùy chỉnh có sẵn; mặc định `vn-footer` (`10 pt` nghiêng giữa trang, ẩn bìa, La Mã tiền nội dung, Ả Rập nội dung chính), hỗ trợ `--page-number-style nd30|thesis`, 6 vị trí, 5 định dạng và xuất `--pdf` qua Word COM / LibreOffice.

---

## 2. Cấu trúc thư mục

```text
docx-report-formatter/
├── .github/workflows/ci.yml              # CI đa phiên bản Python + job thuần stdlib + đóng gói & cài đặt
├── .coderabbit.yaml                      # Cấu hình CodeRabbit review tự động theo bất biến OOXML
├── SKILL.md                              # Hướng dẫn chuẩn cho AI Agent & AI bản web
├── scripts/
│   ├── report_spec.py                    # Quy chuẩn vn-standard, 4 màu cơ bản, thứ tự OOXML, CLI overrides
│   ├── doc_analyzer.py                   # Canonical Style Registry, nhận diện Heading/Cover/Table, lập kế hoạch Section & HF
│   ├── ooxml_audit.py                    # Lõi inspect_docx & audit_docx thuần XML duy nhất (0 phụ thuộc)
│   ├── backend_docx.py                   # Backend thực thi trên python-docx + lxml (lưu nguyên tử)
│   ├── backend_stdlib.py                 # Backend thực thi thuần Python zipfile/ElementTree (0 phụ thuộc)
│   ├── format_docx.py                    # Entrypoint CLI thống nhất (--inspect, định dạng, audit, --pdf)
│   ├── package_skill.py                  # Đóng gói phân phối cho AI Web (7 file phẳng) & AI Agent (8 file chuẩn)
│   └── install_skill.py                  # Cài đặt / đồng bộ vào các AI Agent cục bộ
├── references/
│   └── vietnam-report-standards.md       # Tài liệu quy chuẩn kỹ thuật vn-standard v1.0.0
├── examples/
│   ├── create_sample_report.py           # Sinh bộ báo cáo mẫu gốc & chuẩn hóa (--pdf)
│   ├── bao_cao_mau_goc.docx              # Báo cáo mẫu thô có lỗi định dạng để kiểm thử
│   ├── bao_cao_mau_chuan.docx            # Báo cáo mẫu chuẩn hóa theo vn-standard v1.0.0
│   └── bao_cao_mau_chuan.pdf             # Bản PDF xuất từ báo cáo mẫu chuẩn để đối chiếu trực quan
├── tests/
│   ├── test_spec_and_analyzer.py         # Kiểm thử quy chuẩn, style tiếng Việt & bộ nhận diện
│   ├── test_formatting_rules.py          # Kiểm thử Heading 1–4, TOC phân cấp, LOT/LOF, bảng, ảnh, bìa, màu
│   ├── test_auto_sections_and_paging.py  # Kiểm thử tự tách Section, La Mã/Ả Rập, nd30, thesis, HF
│   ├── test_engine_parity.py             # Hợp đồng kiểm thử đối xứng 100% giữa python-docx và stdlib
│   └── test_packaging_and_examples.py    # Kiểm thử gói Web/Agent, install_skill và bộ báo cáo mẫu
├── pyproject.toml                        # Cấu hình gói chuẩn (v1.0.0, entrypoint CLI `docx-format`)
├── LICENSE                               # MIT License
└── README.md
```

---

## 3. Quy chuẩn `vn-standard` & Cờ CLI chính

| Style đánh số (`--page-number-style`) | Vị trí & Định dạng | Cỡ chữ & Kiểu | Tiền nội dung & Trang đầu |
| :--- | :--- | :--- | :--- |
| `vn-footer` *(mặc định)* | Footer giữa (`X`) | `10.0 pt` nghiêng, `#000000` | Ẩn bìa; tiền nội dung La Mã (`i, ii, iii`); nội dung chính từ `1` |
| `nd30` *(Nghị định 30/2020/NĐ-CP)* | Header giữa (`X`, không kẻ dưới) | `13.0 pt` đứng, `#000000` | Tự ẩn trang 1 kể cả file 1 section |
| `thesis` *(Luận văn / Đồ án)* | Footer giữa (`X`) | `12.0 pt` đứng, `#000000` | Ẩn bìa; tiền nội dung La Mã (`i, ii, iii`); nội dung chính từ `1` |

Các cờ tùy biến CLI trên [format_docx.py](./scripts/format_docx.py) (hoặc lệnh `docx-format` sau khi cài bằng `pip install -e .`):
- **Phân tích & chạy:** `--inspect`, `-o` / `--output`, `--in-place`, `--preset`, `--engine auto|python-docx|stdlib`, `--no-detect-headings`
- **Typography & Lề:** `--font`, `--font-body`, `--font-heading`, `--font-mono`, `--size`, `--line-spacing`, `--space-after`, `--margins`, `--align justify|left`, `--indent`
- **Heading, Bìa & Cấu trúc:** `--h1-align center|left`, `--h1-uppercase` / `--no-h1-uppercase`, `--h1-border` / `--no-h1-border`, `--section-page-break` / `--no-section-page-break`, `--auto-sections` / `--no-auto-sections`, `--cover-border` / `--no-cover-border`
- **Header / Footer:** `--header-mode auto|keep|none`, `--keep-hf`, `--no-header`, `--no-footer`, `--header-left`, `--header-right`, `--footer-left`, `--skip-first-page-hf auto|always|never`
- **Đánh số trang:** `--page-number-style`, `--page-number-pos`, `--page-number-format`, `--page-number-label`, `--page-number-size`, `--page-number-italic` / `--no-page-number-italic`, `--frontmatter-roman` / `--no-frontmatter-roman`, `--page-start-section`, `--no-page-numbers`, `--force-page-numbers`
- **Xuất PDF kiểm chứng:** `--pdf [duong_dan_pdf]`, `--no-update-docx`

---

## 4. Cài đặt & Sử dụng

### Yêu cầu môi trường
- Python `>= 3.10`.
- Khuyến nghị cài đặt gói kèm phụ thuộc `python-docx`, `lxml` (hoặc dùng thẳng ở chế độ thuần Python 0 phụ thuộc qua `--engine stdlib`):
  ```powershell
  py -3 -m pip install -e ".[verify,examples]"
  ```

### A. Cài đặt cho AI Agent cục bộ (Antigravity, Claude Code, Codex, Cursor)
```powershell
py -3 "scripts/install_skill.py" --target detected
```

### B. Đóng gói phân phối cho AI Web & AI Agent (`dist/`)
```powershell
py -3 "scripts/package_skill.py"
```
- **Gemini Web / ChatGPT Web:** tải lên 7 file phẳng trong `dist/web/docx-report-formatter/` hoặc `dist/docx-report-formatter-web.zip`.
- **Claude Web / Custom Skill / Agent:** tải lên `dist/docx-report-formatter-agent.zip`.

### C. Chạy trực tiếp, tái tạo báo cáo mẫu & kiểm thử
```powershell
# Phân tích cấu trúc file .docx
py -3 "scripts/format_docx.py" "examples/bao_cao_mau_goc.docx" --inspect

# Chuẩn hóa định dạng (hoặc dùng lệnh `docx-format` nếu đã cài gói)
py -3 "scripts/format_docx.py" "tai_lieu.docx" -o "tai_lieu_formatted.docx" --pdf

# Tái tạo bộ báo cáo mẫu kèm PDF kiểm chứng
py -3 "examples/create_sample_report.py" --pdf

# Chạy toàn bộ bộ kiểm thử tự động (bao gồm parity 2 engine)
py -3 -m unittest discover -s tests -v
```

---

## Giấy phép

Phát hành theo giấy phép [MIT License](./LICENSE).
