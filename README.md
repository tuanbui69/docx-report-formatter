# docx-report-formatter

Bộ skill và công cụ Python chuyên **chuẩn hóa và định dạng lại tài liệu Microsoft Word (`.docx`) có sẵn** theo quy chuẩn Việt Nam (`vn-standard`) hoặc phong cách tối giản hiện đại (`minimal`) — hoạt động theo nguyên tắc **chỉ định dạng, tuyệt đối không sửa nội dung văn bản gốc**, dùng chung cho cả **AI Agent cục bộ** (Antigravity, Claude Code, Codex, Cursor) lẫn **AI bản web** (Gemini Web, ChatGPT Web, Claude Web).

---

## 1. Tính năng chính

- **Phân tích cấu trúc nhanh (`--inspect`):** Đọc số section, hướng trang (`portrait`/`landscape`), lề trang, khung viền trang, font chữ đang dùng, số Heading hiện có & Heading gõ tay nhận diện được, số bảng/ảnh, trạng thái Header/Footer và phát hiện các lỗi tràn lề, thiếu Style hoặc lỗi giãn chữ (`\n` trong `JUSTIFY`).
- **Chuẩn hóa toàn diện file `.docx` có sẵn ([format_docx.py](./scripts/format_docx.py)):**
  - **Formatting-Only Invariant (Chỉ định dạng, không sửa nội dung):** Tuyệt đối không thay đổi ký tự văn bản gốc, không xóa đoạn/dòng trống có sẵn và không tự thêm hay bịa nội dung vào Header/Footer. Heading 1 dùng thuộc tính hiển thị OOXML `<w:caps/>` (áp dụng cả cho run, style `Heading 1` và `TOC 1` khi có Mục lục) thay cho `.upper()`.
  - **Xuất file an toàn:** Mặc định lưu sang file mới (`<ten>_formatted.docx`) để giữ nguyên bản gốc; tự chuyển sang `/mnt/user-data/outputs/` nếu thư mục upload chỉ đọc trên AI Web; hỗ trợ `--in-place` khi muốn ghi đè.
  - **Khổ giấy, Lề & Trang Ngang:** Chuẩn hóa khổ A4 (`21.0 × 29.7 cm`) và lề chuẩn theo preset (`2.0 - 2.0 - 3.0 - 2.0 cm` cho `vn-standard` hoặc đều `2.2 cm` cho `minimal`), tự động **giữ nguyên hướng trang Ngang (Landscape)** cho từng section ngang.
  - **Bảo vệ Trang bìa & Định vị thông minh:** Bảo vệ style `Title`/`Subtitle` và nội dung trang bìa đầu tài liệu; tự cân đối lề trái/phải khi trang bìa có khung viền `offsetFrom="page"` (giữ nguyên bề rộng vùng in), neo dòng địa điểm & thời gian cuối bìa (`w:framePr`) vào chính giữa sát cạnh dưới bìa, và bật `different_first_page_header_footer`.
  - **Typography, Văn xuôi & Danh sách:** Đồng bộ đủ 4 vùng font Unicode (`ascii`, `hAnsi`, `cs`, `eastAsia`) và xóa theme font ẩn; giữ nguyên font monospace (`Consolas`) cho mã nguồn; căn đều `JUSTIFY` kèm thụt đầu dòng `1.0 cm` (`vn-standard`) hoặc căn trái không thụt đầu dòng (`minimal`), đồng thời bảo toàn danh sách Word (`w:numPr`), style list, đoạn căn giữa/phải và mục gõ tay (`[1] ...`, `•`, `-`); tự tách ngắt dòng mềm (`\n`, `<w:br/>`) trong đoạn `JUSTIFY`.
  - **2 Preset Chuẩn + Chế độ Navy / Đơn sắc (`--monochrome`):** Hỗ trợ `vn-standard` (mặc định: `Times New Roman 13pt`, bảng màu Navy `#002060`, khung bảng đầy đủ) và `minimal` (tối giản hiện đại: `Arial 11.5pt`, lề đều `2.2 cm`, đơn sắc đen-xám, không kẻ dưới H1, bảng thoáng chỉ kẻ ngang kiểu booktabs); hỗ trợ `--monochrome` / `--no-monochrome` và `--table-borders grid|horizontal` linh hoạt.
  - **Style Heading, Bảng & Ảnh:** Tự tạo Style `Heading 1/2/3` kèm `<w:outlineLvl>` nếu file nguồn thiếu (Google Docs, WPS, LibreOffice, PDF→Word) và nâng cấp tiêu đề gõ tay in đậm; định dạng bảng dữ liệu khớp bề rộng vùng in của từng section (`tblLayout="fixed"`, `tblHeader`, `cantSplit`, căn lề cột `STT`/số, hỗ trợ cả khung lưới `grid` lẫn kẻ ngang booktabs `horizontal`), bảo toàn bảng dàn trang không viền & hộp `1×1`, và thu nhỏ ảnh tràn lề giữ đúng tỷ lệ.
  - **Header/Footer, Audit & Xuất PDF:** Ở chế độ `auto`, giữ nguyên nội dung Header/Footer có sẵn, chỉ đánh số `Trang X / Y` khi Footer trống và tôn trọng đánh số lại từ `1` (`w:pgNumType w:start="1"`) ở section nội dung chính; tự động chạy kiểm tra cấu trúc (`audit`) sau khi lưu và hỗ trợ xuất PDF (`--pdf`) qua Microsoft Word COM (cập nhật TOC/Fields) hoặc LibreOffice Headless kèm thống kê trang trắng bằng `pypdf`.
- **Động cơ dự phòng thuần Python ([stdlib_fallback.py](./scripts/stdlib_fallback.py)):** Tự động kích hoạt khi sandbox thiếu `python-docx` (chỉ dùng `zipfile` + `xml.etree.ElementTree`, 0 phụ thuộc ngoài; có thể chọn trực tiếp qua `--engine stdlib`).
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
├── SKILL.md                              # Hướng dẫn chuẩn cho AI Agent & AI bản web
├── scripts/
│   ├── format_docx.py                    # Script chính (--inspect, định dạng, audit, --pdf)
│   ├── docx_helpers.py                   # Thư viện thao tác OOXML qua python-docx
│   ├── report_presets.py                 # Bộ preset (vn-standard, minimal), bảng màu & helper bìa
│   ├── stdlib_fallback.py                # Động cơ dự phòng thuần Python (0 phụ thuộc)
│   ├── package_skill.py                  # Đóng gói phân phối cho AI Web & AI Agent
│   ├── install_skill.py                  # Cài đặt / đồng bộ vào các AI Agent cục bộ
│   ├── package_gemini_web.py             # Wrapper tương thích ngược của package_skill.py
│   └── reformat_report.py                # Wrapper tương thích ngược của format_docx.py
├── references/
│   └── vietnam-report-standards.md       # Thông số preset vn-standard, minimal & quy tắc bảo toàn
├── examples/
│   ├── create_sample_report.py           # Script tạo bộ báo cáo mẫu gốc, vn-standard & minimal (--pdf)
│   ├── bao_cao_mau_goc.docx              # Báo cáo mẫu thô có nhiều lỗi định dạng để thử nghiệm
│   ├── bao_cao_mau_chuan.docx            # Bản mẫu đã chuẩn hóa (vn-standard + monochrome)
│   ├── bao_cao_mau_chuan.pdf             # Bản PDF xuất từ bao_cao_mau_chuan.docx để đối chiếu
│   ├── bao_cao_mau_minimal.docx          # Bản mẫu đã chuẩn hóa theo preset minimal (booktabs)
│   └── bao_cao_mau_minimal.pdf           # Bản PDF xuất từ bao_cao_mau_minimal.docx để đối chiếu
├── tests/
│   └── test_formatter.py                 # Bộ kiểm thử tự động (17 test cases)
├── pyproject.toml
├── LICENSE                               # MIT License
└── README.md
```

---

## 3. Các Preset Chuẩn (`vn-standard` & `minimal`) & Cờ Tùy Biến

| Preset (và alias) | Mục đích | Khổ & Lề (T / B / L / R) | Bề rộng in | Typography, Bảng & Màu mặc định |
| :--- | :--- | :--- | :---: | :--- |
| `vn-standard` *(mặc định)*<br/>`vn`, `standard`, `academic`, `thesis`, `report` | Báo cáo kỹ thuật, đồ án, luận văn, tài liệu Việt Nam | A4 (`2.0 / 2.0 / 3.0 / 2.0 cm`, giữ trang Ngang) | Dọc `16.0 cm` · Ngang `24.7 cm` | `Times New Roman 13 pt` (`JUSTIFY`, thụt `1.0 cm`, giãn `1.3`), H1 `15 pt` `<w:caps/>` kẻ dưới Navy `#002060`, bảng khung lưới xen kẽ màu |
| `minimal`<br/>`min`, `minimalist`, `clean`, `simple` | Báo cáo hiện đại, tài liệu công nghệ, đề xuất gọn thoáng | A4 (`2.2 / 2.2 / 2.2 / 2.2 cm`, giữ trang Ngang) | Dọc `16.6 cm` · Ngang `25.3 cm` | `Arial 11.5 pt` (`LEFT`, không thụt đầu dòng, giãn `1.3`), đơn sắc `#111111`/`#1F1F1F`, H1 `15 pt` tự nhiên không kẻ dưới, bảng thoáng chỉ kẻ ngang (booktabs) |

Các cờ tùy biến CLI đầy đủ trên [format_docx.py](./scripts/format_docx.py):
- **Kiểm tra & luồng chạy:** `--inspect`, `-o` / `--output`, `--in-place`, `--preset vn-standard|minimal`, `--engine auto|python-docx|stdlib`, `--no-detect-headings`
- **Font & cỡ chữ:** `--font`, `--font-body`, `--font-heading`, `--font-mono`, `--size`
- **Lề & giãn cách:** `--margins "T"` hoặc `--margins "T,B,L,R"`, `--line-spacing`, `--space-after`, `--align justify|left`, `--indent`
- **Tiêu đề, bảng & màu sắc:** `--h1-uppercase` / `--no-h1-uppercase`, `--h1-border` / `--no-h1-border`, `--monochrome` / `--no-monochrome`, `--table-borders grid|horizontal`
- **Header / Footer:** `--header-mode auto|keep|none`, `--keep-hf`, `--no-header`, `--no-footer`, `--header-left`, `--header-right`, `--footer-left`, `--skip-first-page-hf auto|always|never`
- **Xuất PDF kiểm chứng:** `--pdf [duong_dan_pdf]`, `--no-update-docx`

---

## 4. Hướng dẫn cài đặt & sử dụng

### Yêu cầu môi trường
- Python `>= 3.10`.
- Khuyến nghị cài đặt `python-docx>=1.1.0` và `lxml>=5.0.0` (tùy chọn `pypdf>=4.0.0` để kiểm tra PDF, `pillow>=10.0.0` nếu cần chạy lại [create_sample_report.py](./examples/create_sample_report.py)):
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
2. Nhắn yêu cầu định dạng (ví dụ: *"Định dạng lại file này giúp tôi"*, *"Định dạng theo phong cách minimal tối giản"* hoặc *"Định dạng đơn sắc, Arial 12pt, lề 2cm, giữ nguyên header cũ"*), AI sẽ đọc [SKILL.md](./SKILL.md), chạy `--inspect` rồi xuất file `<ten>_formatted.docx` cho bạn tải về.

### C. Trải nghiệm nhanh với Bộ ví dụ mẫu (`examples/`)
Kho mã nguồn đi kèm bộ file minh họa thực tế trong thư mục `examples/` để đối chiếu trực quan giữa 2 preset:
- [bao_cao_mau_goc.docx](./examples/bao_cao_mau_goc.docx): Tài liệu mẫu chứa nhiều lỗi định dạng phổ biến (sai khổ Letter/lề hẹp, lẫn font Arial/Calibri/Tahoma, tiêu đề gõ tay chưa gắn Style, đoạn `JUSTIFY` chứa `\n`, ảnh và bảng tràn lề, trang ngang, trang bìa có khung viền).
- [bao_cao_mau_chuan.docx](./examples/bao_cao_mau_chuan.docx) & [bao_cao_mau_chuan.pdf](./examples/bao_cao_mau_chuan.pdf): Kết quả sau khi chuẩn hóa theo `vn-standard` kết hợp `--monochrome --no-h1-border`.
- [bao_cao_mau_minimal.docx](./examples/bao_cao_mau_minimal.docx) & [bao_cao_mau_minimal.pdf](./examples/bao_cao_mau_minimal.pdf): Kết quả sau khi chuẩn hóa theo `--preset minimal` (`Arial 11.5pt`, lề đều `2.2 cm`, căn trái không thụt đầu dòng, H1 tự nhiên không kẻ dưới, bảng thoáng chỉ kẻ ngang booktabs).

```powershell
# Kiểm tra cấu trúc file mẫu gốc
py -3 "scripts/format_docx.py" "examples/bao_cao_mau_goc.docx" --inspect

# Tái tạo đồng thời toàn bộ file mẫu cho cả vn-standard và minimal (thêm --pdf nếu máy có Word hoặc LibreOffice)
py -3 "examples/create_sample_report.py" --pdf
```

### D. Chạy trực tiếp qua CLI & Kiểm thử
```powershell
# Phân tích nhanh file .docx
py -3 "scripts/format_docx.py" "tai_lieu.docx" --inspect

# Định dạng theo quy chuẩn vn-standard (mặc định) + tự động kiểm tra cấu trúc
py -3 "scripts/format_docx.py" "tai_lieu.docx"

# Định dạng theo preset tối giản hiện đại (Arial 11.5pt, lề đều 2.2cm, đơn sắc, bảng chỉ kẻ ngang)
py -3 "scripts/format_docx.py" "tai_lieu.docx" --preset minimal

# Định dạng vn-standard ở chế độ đơn sắc đen trắng và xuất thêm PDF (nếu có Word hoặc LibreOffice)
py -3 "scripts/format_docx.py" "tai_lieu.docx" --monochrome --no-h1-border --pdf

# Định dạng tùy biến font/cỡ chữ/lề hoặc ép chạy động cơ thuần Python (stdlib)
py -3 "scripts/format_docx.py" "tai_lieu.docx" --font "Arial" --size 12 --margins "2,2,2.5,2" --engine stdlib

# Chạy toàn bộ 17 kiểm thử tự động
py -3 "tests/test_formatter.py"
```

---

## Giấy phép

Phát hành theo giấy phép [MIT License](./LICENSE).
