# docx-report-formatter

Bộ skill và công cụ Python chuyên **chuẩn hóa và định dạng lại tài liệu Microsoft Word (`.docx`) có sẵn** theo quy chuẩn Việt Nam (`vn-standard`) — hoạt động theo nguyên tắc **chỉ định dạng, tuyệt đối không sửa nội dung văn bản gốc**, dùng chung cho cả **AI Agent cục bộ** (Antigravity, Claude Code, Codex, Cursor) lẫn **AI bản web** (Gemini Web, ChatGPT Web, Claude Web).

---

## 1. Tính năng chính

- **Phân tích cấu trúc nhanh (`--inspect`):** Đọc số section, hướng trang (`portrait`/`landscape`), lề trang, khung viền trang, trạng thái đánh số trang (`pg_num_type`, `different_first_page`, `header_state`, `footer_state`, `has_page_number_field`), font chữ đang dùng, số Heading hiện có & Heading gõ tay nhận diện được, số bảng/ảnh, và phát hiện các lỗi tràn lề, thiếu Style hoặc lỗi giãn chữ (`\n` trong `JUSTIFY`).
- **Chuẩn hóa toàn diện file `.docx` có sẵn ([format_docx.py](./scripts/format_docx.py)):**
  - **Formatting-Only Invariant (Chỉ định dạng, không sửa nội dung):** Tuyệt đối không thay đổi ký tự văn bản gốc, không xóa đoạn/dòng trống có sẵn và không tự thêm hay bịa nội dung vào Header/Footer. Heading 1 dùng thuộc tính hiển thị OOXML `<w:caps/>` (áp dụng cả cho run, style `Heading 1` và `TOC 1` khi có Mục lục) thay cho `.upper()`.
  - **Xuất file an toàn:** Mặc định lưu sang file mới (`<ten>_formatted.docx`) để giữ nguyên bản gốc; tự chuyển sang `/mnt/user-data/outputs/` nếu thư mục upload chỉ đọc trên AI Web; hỗ trợ `--in-place` khi muốn ghi đè.
  - **Khổ giấy, Lề & Trang Ngang:** Chuẩn hóa khổ A4 (`21.0 × 29.7 cm`) và lề `2.0 - 2.0 - 3.0 - 2.0 cm`, tự động **giữ nguyên hướng trang Ngang (Landscape)** cho từng section ngang.
  - **Bảo vệ Trang bìa & Định vị thông minh:** Bảo vệ style `Title`/`Subtitle` và nội dung trang bìa đầu tài liệu; tự cân đối lề trái/phải khi trang bìa có khung viền `offsetFrom="page"` (giữ vùng in `16.0 cm`), neo dòng địa điểm & thời gian cuối bìa (`w:framePr`) vào chính giữa sát cạnh dưới bìa, và bật `different_first_page_header_footer`.
  - **Typography, Văn xuôi & Danh sách:** Đồng bộ đủ 4 vùng font Unicode (`ascii`, `hAnsi`, `cs`, `eastAsia`) và xóa theme font ẩn; giữ nguyên font monospace (`Consolas`) cho mã nguồn; căn đều `JUSTIFY`, thụt đầu dòng `1.0 cm` cho văn xuôi mới nhưng bảo toàn danh sách Word (`w:numPr`), style list, đoạn căn giữa/phải và mục gõ tay (`[1] ...`, `•`, `-`); tự tách ngắt dòng mềm (`\n`, `<w:br/>`) trong đoạn `JUSTIFY`.
  - **Bảng màu cơ bản 4 màu:** Áp dụng đồng bộ 4 màu cơ bản (`#000000` cho toàn bộ chữ, kẻ H1 và viền trang bìa; `#808080` cho viền bảng/Header/đoạn; `#F2F2F2` cho nền tiêu đề bảng & shading trung hòa; `#FFFFFF` cho nền dòng dữ liệu) và tự động trung hòa mọi màu nổi có sẵn trong tài liệu sang bảng màu cơ bản; mặc định tắt đường kẻ dưới Heading 1 (bật khi cần bằng `--h1-border`).
  - **Style Heading, Sang trang mục lớn, Bảng & Ảnh:** Tự tạo Style `Heading 1/2/3` kèm `<w:outlineLvl>` nếu file nguồn thiếu (Google Docs, WPS, LibreOffice, PDF→Word) và nâng cấp tiêu đề gõ tay in đậm; mặc định bắt đầu mỗi mục lớn tiếp theo (`MỤC LỤC`, `DANH MỤC BẢNG BIỂU`, `DANH MỤC HÌNH ẢNH`, `Heading 1`, `TÀI LIỆU THAM KHẢO`...) ở trang mới bằng `<w:pageBreakBefore/>` (tránh trang trắng khi đã có ngắt trang/section, tắt bằng `--no-section-page-break`); chuẩn hóa style `TOC 1–3`, `TableofFigures` (`Danh mục bảng/hình`) và cả chú thích dùng field `SEQ`; định dạng bảng dữ liệu khớp bề rộng vùng in của từng section (`tblLayout="fixed"`, `tblHeader`, `cantSplit`, căn lề cột `STT`/số), bảo toàn bảng dàn trang không viền & hộp `1×1`, và thu nhỏ ảnh tràn lề giữ đúng tỷ lệ.
  - **Header/Footer, Đánh số trang, Audit & Xuất PDF:** Ở chế độ `auto`, giữ nguyên nội dung Header/Footer tùy chỉnh có sẵn (kể cả section kế thừa `link_to_previous`); mặc định ẩn trang bìa, đánh số La Mã thường (`i, ii, iii`) ở Footer căn giữa cho phần tiền nội dung đã tách section (`Mục lục`, `Danh mục`...) và số Ả Rập (`1, 2, 3`) cho nội dung chính (tắt phần tiền nội dung bằng `--no-frontmatter-roman`); hỗ trợ tùy biến linh hoạt qua `--page-number-style` (`vn-footer`, `nd30` Header giữa chuẩn Nghị định 30, `thesis` Footer giữa `12pt` đứng kèm La Mã tiền nội dung), 6 vị trí Header/Footer, 5 định dạng số trang, bắt đầu lại từ section chỉ định (`--page-start-section`), ẩn trang 1 cho file 1 section có bìa; tự động chạy kiểm tra cấu trúc (`audit`) sau khi lưu và hỗ trợ xuất PDF (`--pdf`) qua Microsoft Word COM (tự động cập nhật cả `TablesOfContents` & `TablesOfFigures`) hoặc LibreOffice Headless kèm thống kê trang trắng bằng `pypdf`.
- **Động cơ dự phòng thuần Python ([stdlib_fallback.py](./scripts/stdlib_fallback.py)):** Tự động kích hoạt khi sandbox thiếu `python-docx` (chỉ dùng `zipfile` + `xml.etree.ElementTree`, 0 phụ thuộc ngoài; hỗ trợ tạo mới XML Header/Footer & đánh số trang tương đương `python-docx`, có thể chọn trực tiếp qua `--engine stdlib`).
- **Đóng gói & cài đặt đa nền tảng:**
  - [package_skill.py](./scripts/package_skill.py): xuất đồng thời **gói AI Web** (5 file phẳng + `.zip`) và **gói AI Agent** (7 file chuẩn gồm `SKILL.md` + `scripts/` + `references/` + `.zip`).
  - [install_skill.py](./scripts/install_skill.py): cài đặt / đồng bộ sạch skill vào các thư mục AI Agent trên máy (`antigravity`, `claude`, `codex`, `cursor`, `agents`) hoặc phạm vi dự án.

---

## 2. Cấu trúc thư mục

```text
docx-report-formatter/
├── .github/
│   └── workflows/
│       └── ci.yml                        # CI kiểm thử tự động & đóng gói trên Python 3.10 / 3.12 / 3.13
├── .coderabbit.yaml                      # Cấu hình CodeRabbit review tự động theo bất biến OOXML
├── SKILL.md                              # Hướng dẫn chuẩn cho AI Agent & AI bản web
├── scripts/
│   ├── format_docx.py                    # Script chính (--inspect, định dạng, audit, --pdf)
│   ├── docx_helpers.py                   # Thư viện thao tác OOXML qua python-docx
│   ├── report_presets.py                 # Quy chuẩn vn-standard, bảng màu cơ bản & helper bìa/section
│   ├── stdlib_fallback.py                # Động cơ dự phòng thuần Python (0 phụ thuộc)
│   ├── package_skill.py                  # Đóng gói phân phối cho AI Web & AI Agent
│   ├── install_skill.py                  # Cài đặt / đồng bộ vào các AI Agent cục bộ
│   ├── package_gemini_web.py             # Wrapper tương thích ngược của package_skill.py
│   └── reformat_report.py                # Wrapper tương thích ngược của format_docx.py
├── references/
│   └── vietnam-report-standards.md       # Thông số chuẩn vn-standard & quy tắc bảo toàn
├── examples/
│   ├── create_sample_report.py           # Script tạo bộ báo cáo mẫu gốc & chuẩn hóa (--pdf)
│   ├── bao_cao_mau_goc.docx              # Báo cáo mẫu thô có nhiều lỗi định dạng để thử nghiệm
│   ├── bao_cao_mau_chuan.docx            # Bản mẫu đã chuẩn hóa theo vn-standard (bảng màu cơ bản 4 màu)
│   └── bao_cao_mau_chuan.pdf             # Bản PDF xuất từ bao_cao_mau_chuan.docx để đối chiếu
├── tests/
│   └── test_formatter.py                 # Bộ kiểm thử tự động (22 test cases)
├── pyproject.toml
├── LICENSE                               # MIT License
└── README.md
```

---

## 3. Quy chuẩn `vn-standard` & Cờ Tùy Biến

| Preset | Mục đích | Khổ & Lề (T / B / L / R) | Bề rộng in | Typography & Màu mặc định |
| :--- | :--- | :--- | :---: | :--- |
| `vn-standard` *(duy nhất)* | Báo cáo kỹ thuật, đồ án, luận văn, tài liệu Việt Nam | A4 (`2.0 / 2.0 / 3.0 / 2.0 cm`, giữ nguyên trang Ngang) | Dọc `16.0 cm` · Ngang `24.7 cm` | `Times New Roman`, nội dung `13 pt` (`JUSTIFY`, thụt đầu dòng `1.0 cm`, giãn dòng `1.3`), chữ `#000000`, viền `#808080`, tiêu đề bảng `#F2F2F2`, nền dữ liệu `#FFFFFF` |

### Các mẫu đánh số trang (`--page-number-style`) & định dạng
| Style | Vị trí & Định dạng | Cỡ chữ & Kiểu | Tiền nội dung & Trang đầu |
| :--- | :--- | :--- | :--- |
| `vn-footer` *(mặc định)* | Footer giữa (`X`) | `10.0 pt` nghiêng, `#000000` | Ẩn trang bìa (nếu có); tiền nội dung tách section đánh số La Mã (`i, ii, iii`); nội dung chính từ `1` (ẩn trang 1 nếu file 1 section có bìa + ngắt trang) |
| `nd30` *(Nghị định 30/2020/NĐ-CP)* | Header giữa (`X`, không kẻ dưới Header) | `13.0 pt` đứng, `#000000` | Tự ẩn trang 1 (kể cả file 1 section) trừ `--skip-first-page-hf never` |
| `thesis` *(Luận văn / Đồ án)* | Footer giữa (`X`) | `12.0 pt` đứng, `#000000` | Ẩn trang bìa (nếu có); tiền nội dung đánh số La Mã (`i, ii, iii`), nội dung chính đánh số Ả Rập từ `1` |

- **5 định dạng (`--page-number-format`):** `page-of-total` (`Trang X / Y`), `page` (`Trang X`), `number` (`X`), `x-of-y` (`X / Y`), `dash` (`- X -`).
- **6 vị trí (`--page-number-pos`):** `footer-right`, `footer-center`, `footer-left`, `header-center`, `header-right`, `header-left` (hoặc `none` / `--no-page-numbers`).

Các cờ tùy biến CLI đầy đủ trên [format_docx.py](./scripts/format_docx.py):
- **Kiểm tra & luồng chạy:** `--inspect`, `-o` / `--output`, `--in-place`, `--preset`, `--engine auto|python-docx|stdlib`, `--no-detect-headings`
- **Font & cỡ chữ:** `--font`, `--font-body`, `--font-heading`, `--font-mono`, `--size`
- **Lề & giãn cách:** `--margins "T"` hoặc `--margins "T,B,L,R"`, `--line-spacing`, `--space-after`, `--align justify|left`, `--indent`
- **Tiêu đề Heading:** `--h1-uppercase` / `--no-h1-uppercase`, `--h1-border` / `--no-h1-border`, `--section-page-break` / `--no-section-page-break`
- **Header / Footer:** `--header-mode auto|keep|none`, `--keep-hf`, `--no-header`, `--no-footer`, `--header-left`, `--header-right`, `--footer-left`, `--skip-first-page-hf auto|always|never`
- **Đánh số trang:** `--page-number-style vn-footer|nd30|thesis`, `--page-number-pos footer-right|footer-center|footer-left|header-center|header-right|header-left|none`, `--page-number-format page-of-total|page|number|x-of-y|dash`, `--page-number-label`, `--page-number-size`, `--page-number-italic` / `--no-page-number-italic`, `--frontmatter-roman` / `--no-frontmatter-roman`, `--page-start-section`, `--no-page-numbers`, `--force-page-numbers`
- **Xuất PDF kiểm chứng:** `--pdf [duong_dan_pdf]`, `--no-update-docx`

---

## 4. Hướng dẫn cài đặt & sử dụng

### Yêu cầu môi trường
- Python `>= 3.10`.
- Khuyến nghị cài đặt `python-docx>=1.1.0` và `lxml>=5.0.0` (tùy chọn `pypdf>=4.0.0` để kiểm tra PDF, `pillow>=10.0.0` để vẽ chữ sơ đồ chi tiết khi chạy lại [create_sample_report.py](./examples/create_sample_report.py) — nếu thiếu Pillow vẫn tự tạo PNG dự phòng):
  ```powershell
  py -3 -m pip install "python-docx>=1.1.0" "lxml>=5.0.0" "pypdf>=4.0.0"
  ```
- Nếu môi trường không cài sẵn thư viện ngoài, `format_docx.py` vẫn chạy được ngay nhờ động cơ dự phòng thuần Python [stdlib_fallback.py](./scripts/stdlib_fallback.py).

### A. Dùng cho AI Agent (Antigravity, Claude Code, Codex, Cursor)
Cài đặt/đồng bộ tự động vào tất cả các thư mục skill đã phát hiện trên máy:
```powershell
py -3 "scripts/install_skill.py" --target detected
```
Hoặc chỉ định rõ Agent đích, phạm vi dự án, hay kiểm thử trước bằng `--dry-run`:
```powershell
# Antigravity (~/.gemini/config/skills/docx-report-formatter)
py -3 "scripts/install_skill.py" --target antigravity

# Claude Code / Codex / Cursor / chuẩn chung (~/.agents/skills) hoặc tất cả (all)
py -3 "scripts/install_skill.py" --target claude
py -3 "scripts/install_skill.py" --target codex
py -3 "scripts/install_skill.py" --target cursor
py -3 "scripts/install_skill.py" --target all

# Phạm vi dự án (.agents/skills, hoặc .claude/skills / .cursor/skills khi kèm --target)
py -3 "scripts/install_skill.py" --project "D:\DuAnCuaToi"
```

### B. Dùng cho các AI bản web (Gemini Web, ChatGPT Web, Claude Web)
1. Chạy lệnh đóng gói để sinh các gói sạch tại `dist/`:
   ```powershell
   py -3 "scripts/package_skill.py"
   ```
   - **Gemini Web / ChatGPT Web:** Đính kèm 5 file phẳng trong `dist/web/docx-report-formatter/` (`SKILL.md`, `format_docx.py`, `docx_helpers.py`, `report_presets.py`, `stdlib_fallback.py`) hoặc file nén `dist/docx-report-formatter-web.zip` cùng file `.docx` cần định dạng.
   - **Claude Web (Custom Skill hoặc chat):** Tải lên `dist/docx-report-formatter-agent.zip` (gồm 7 file chuẩn) hoặc 5 file phẳng từ `dist/web/docx-report-formatter/` kèm file `.docx`.
2. Nhắn yêu cầu định dạng (ví dụ: *"Định dạng lại file này giúp tôi"* hoặc *"Định dạng Arial 12pt, lề 2cm, bật kẻ dưới Heading 1, giữ nguyên header cũ"*), AI sẽ đọc [SKILL.md](./SKILL.md), chạy `--inspect` rồi xuất file `<ten>_formatted.docx` cho bạn tải về.

### C. Trải nghiệm nhanh với Bộ ví dụ mẫu (`examples/`)
Kho mã nguồn đi kèm bộ file minh họa thực tế trong thư mục `examples/`:
- [bao_cao_mau_goc.docx](./examples/bao_cao_mau_goc.docx): Tài liệu mẫu chứa nhiều lỗi định dạng phổ biến (sai khổ Letter/lề hẹp, lẫn font Arial/Calibri/Tahoma, tiêu đề gõ tay chưa gắn Style, đoạn `JUSTIFY` chứa `\n`, ảnh và bảng tràn lề, trang ngang, trang bìa có khung viền).
- [bao_cao_mau_chuan.docx](./examples/bao_cao_mau_chuan.docx) & [bao_cao_mau_chuan.pdf](./examples/bao_cao_mau_chuan.pdf): Kết quả sau khi chuẩn hóa mặc định theo `vn-standard` (bảng màu cơ bản 4 màu, tự sang trang mục lớn, ẩn trang bìa, đánh số La Mã `i, ii, iii` ở Footer cho phần Mục lục/Danh mục và số Ả Rập `1, 2, 3...` cho nội dung chính và phụ lục ngang).

```powershell
# Kiểm tra cấu trúc file mẫu gốc
py -3 "scripts/format_docx.py" "examples/bao_cao_mau_goc.docx" --inspect

# Tái tạo lại bộ ví dụ mẫu (thêm --pdf nếu máy có Word hoặc LibreOffice)
py -3 "examples/create_sample_report.py" --pdf
```

### D. Chạy trực tiếp qua CLI & Kiểm thử
```powershell
# Phân tích nhanh file .docx
py -3 "scripts/format_docx.py" "tai_lieu.docx" --inspect

# Định dạng theo quy chuẩn vn-standard + tự động kiểm tra cấu trúc
py -3 "scripts/format_docx.py" "tai_lieu.docx"

# Định dạng theo quy chuẩn vn-standard và xuất thêm PDF (nếu có Word hoặc LibreOffice)
py -3 "scripts/format_docx.py" "tai_lieu.docx" --pdf

# Đánh số trang chuẩn Nghị định 30 (Header giữa 13pt, ẩn trang 1) hoặc luận văn (Footer giữa + La Mã tiền nội dung)
py -3 "scripts/format_docx.py" "tai_lieu.docx" --page-number-style nd30
py -3 "scripts/format_docx.py" "tai_lieu.docx" --page-number-style thesis

# Định dạng tùy biến font/cỡ chữ/lề hoặc ép chạy động cơ thuần Python (stdlib)
py -3 "scripts/format_docx.py" "tai_lieu.docx" --font "Arial" --size 12 --margins "2,2,2.5,2" --engine stdlib

# Chạy toàn bộ 22 kiểm thử tự động
py -3 "tests/test_formatter.py"
```

---

## Giấy phép

Phát hành theo giấy phép [MIT License](./LICENSE).
