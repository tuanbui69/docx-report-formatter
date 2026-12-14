---
name: docx-report-formatter
description: >-
  Chuẩn hóa và định dạng tài liệu Microsoft Word (.docx) có sẵn theo quy chuẩn Việt Nam (vn-standard)
  hoặc phong cách tối giản hiện đại (minimal): chỉ định dạng tuyệt đối không sửa nội dung gốc, khổ A4 &
  lề chuẩn (bảo toàn trang ngang), đồng bộ font Unicode 4 vùng (Times New Roman / Arial), nhận diện/tạo
  Style Heading 1-3 (<w:caps/>), hỗ trợ chế độ đơn sắc (--monochrome) và bảng kẻ ngang booktabs, bảo vệ
  khung trang bìa & danh sách, căn chỉnh bảng biểu & co giãn ảnh vừa vùng in, tách lỗi giãn chữ (\n trong
  JUSTIFY), bảo toàn Header/Footer & đánh số trang thông minh, kèm kiểm tra cấu trúc tự động. Tương thích
  cả AI Agent cục bộ (Antigravity, Claude Code, Codex, Cursor) lẫn AI bản web (Gemini Web, ChatGPT Web,
  Claude Web) nhờ động cơ dự phòng Python thuần.
---

# Định Dạng & Chuẩn Hóa Tài Liệu Word (.docx)

Skill này giúp phân tích và chuẩn hóa định dạng cho tài liệu `.docx` có sẵn — chạy thống nhất trên cả **AI Agent cục bộ** (Antigravity, Claude Code, Codex, Cursor...) lẫn **sandbox của AI bản web** (Gemini Web, ChatGPT Web, Claude Web).

---

## 1. Nhận Diện Môi Trường & Định Vị Script

Trước khi chạy lệnh, xác định vị trí script chính `format_docx.py` và file `.docx` của người dùng:

1. **Đường dẫn tới `format_docx.py`** (kiểm tra theo thứ tự ưu tiên):
   - **AI Agent / Kho mã nguồn chuẩn:** `<thư_mục_chứa_SKILL.md>/scripts/format_docx.py`
   - **Gói phẳng cho AI bản web:** `<thư_mục_chứa_SKILL.md>/format_docx.py` hoặc ngay tại `./format_docx.py`
   - **Sandbox upload trên AI bản web:** `/mnt/data/format_docx.py` hoặc `/mnt/user-data/uploads/format_docx.py`
2. **File `.docx` đầu vào & đầu ra:**
   - **AI Agent cục bộ:** Dùng đường dẫn file người dùng chỉ định trong workspace hiện tại. Mặc định xuất ra `<ten_file>_formatted.docx` ngay cạnh file gốc (không ghi đè file gốc trừ khi được yêu cầu `--in-place`).
   - **AI bản web:** Kiểm tra file tải lên trong thư mục hiện tại, `/mnt/data/` (Gemini/ChatGPT) hoặc `/mnt/user-data/uploads/` (Claude Web). Nếu chạy trên Claude Web (thư mục `uploads/` chỉ đọc), `format_docx.py` sẽ tự động xuất file kết quả vào `/mnt/user-data/outputs/<ten>_formatted.docx` (hoặc truyền rõ `-o /mnt/user-data/outputs/...`).
3. **Trình thông dịch Python & phụ thuộc:**
   - Trên **Linux / macOS / sandbox AI bản web**: dùng `python3` (hoặc `python`).
   - Trên **Windows AI Agent**: dùng `py -3` (hoặc Python trong `.venv` nếu dự án có sẵn).
   - **Không cần tự `pip install`:** `format_docx.py` ưu tiên dùng `python-docx` nếu môi trường đã có sẵn; nếu thiếu hoặc bị chặn mạng, script **tự động chuyển sang `stdlib_fallback.py` (thuần Python)** để xử lý toàn bộ định dạng lõi trên XML sẵn có.

---

## 2. Các Preset Chuẩn (`vn-standard` & `minimal`) và Cờ Tùy Biến

Skill hỗ trợ **2 preset chuẩn** thông qua cờ `--preset`:
- **`vn-standard`** *(mặc định — alias: `vn`, `standard`, `academic`, `thesis`, `report`, `default`)*: Báo cáo kỹ thuật, đồ án, luận văn, tài liệu học thuật tại Việt Nam.
- **`minimal`** *(tối giản — alias: `min`, `minimalist`, `clean`, `simple`)*: Tài liệu công nghệ, báo cáo doanh nghiệp hiện đại, ghi chú kỹ thuật thoáng gọn, đơn sắc và bảng kẻ ngang kiểu booktabs.

| Thông số | `vn-standard` *(mặc định)* | `minimal` *(tối giản hiện đại)* |
| :--- | :--- | :--- |
| **Khổ giấy & Hướng** | A4 (`21.0 x 29.7 cm`, bảo toàn trang Ngang) | A4 (`21.0 x 29.7 cm`, bảo toàn trang Ngang) |
| **Lề trang (T - B - L - R)** | `2.0 - 2.0 - 3.0 - 2.0 cm` (in Dọc `16.0 cm`, Ngang `24.7 cm`) | `2.2 - 2.2 - 2.2 - 2.2 cm` (in Dọc `16.6 cm`, Ngang `25.3 cm`) |
| **Phông chữ** | `Times New Roman` (4 vùng Unicode) · Mã nguồn: `Consolas` | `Arial` (4 vùng Unicode) · Mã nguồn: `Consolas` |
| **Văn xuôi** | `13.0 pt`, giãn dòng `1.3`, cách sau `6.0 pt`, thụt đầu dòng `1.0 cm`, `JUSTIFY`, `#1F1F1F` | `11.5 pt`, giãn dòng `1.3`, cách sau `6.0 pt`, không thụt đầu dòng (`0.0 cm`), `LEFT`, `#1F1F1F` |
| **Heading 1 / 2 / 3** | H1 `15 pt` Bold `<w:caps/>` `#002060` kẻ dưới · H2 `13.5 pt` Bold `#1F497D` · H3 `13 pt` Bold Italic `#2E5A88` | Đơn sắc: H1 `15 pt` Bold (giữ hoa/thường gốc, không kẻ dưới) `#111111` · H2 `13 pt` Bold `#1F1F1F` · H3 `12 pt` Bold `#333333` |
| **Bảng & Chú thích** | Khung lưới `grid` `11.5 pt`, header nền `#E8EEF5` chữ `#002060` Bold, xen kẽ `#F8FAFC` · Caption `11.5 pt` Italic | Chỉ kẻ ngang `horizontal` (booktabs) `10.5 pt`, nền trắng thoáng không sọc, chữ header `#111111` Bold · Caption `10.5 pt` Italic |
| **Header / Footer** | `10.0 pt`, `#595959`, giữ nguyên Header/Footer cũ, đánh số `Trang X / Y` khi Footer trống | `9.5 pt`, `#666666`, giữ nguyên Header/Footer cũ, đánh số `Trang X / Y` khi Footer trống |

### Các cờ tùy biến ghi đè (khi người dùng có yêu cầu riêng)
- **Preset, Font & cỡ chữ:** `--preset vn-standard|minimal`, `--font "Arial"`, `--font-body "..."`, `--font-heading "..."`, `--font-mono "..."`, `--size 12`
- **Lề & giãn cách:** `--margins "2.0"` hoặc `--margins "2.0,2.0,3.0,2.0"` (`Top,Bottom,Left,Right` cm), `--line-spacing 1.5`, `--space-after 6`, `--align justify|left`, `--indent 1.0`
- **Tiêu đề, Bảng & Màu sắc:** `--no-h1-uppercase` / `--h1-uppercase`, `--no-h1-border` / `--h1-border`, `--no-detect-headings`, `--monochrome` / `--no-monochrome`, `--table-borders grid|horizontal`
- **Header / Footer:** `--keep-hf` (giữ nguyên nội dung cũ, chỉ đồng bộ font), `--no-header`, `--no-footer`, `--header-mode auto|keep|none`, `--header-left "..."`, `--header-right "..."`, `--footer-left "..."`, `--skip-first-page-hf auto|always|never`
- **Luồng xử lý & Xuất bản:** `--in-place` (ghi đè file gốc), `--engine auto|python-docx|stdlib`, `--pdf [duong_dan]` (xuất thêm PDF qua Word COM hoặc LibreOffice), `--no-update-docx`

---

## 3. Quy Trình Thực Thi 3 Bước

Gọi `<FORMAT_SCRIPT>` là đường dẫn tới `format_docx.py` đã định vị ở mục 1 (VD: `"<skill_dir>/scripts/format_docx.py"` hoặc `format_docx.py`), và `<PYTHON>` là `py -3` (Windows) hoặc `python3` (Linux/macOS/Web).

### Bước 1: Phân tích cấu trúc tài liệu (`--inspect`)
Luôn chạy kiểm tra cấu trúc trước để nắm hiện trạng file `.docx` mà không làm thay đổi file:
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --inspect
```
Kết quả JSON trả về cho biết: số section & hướng trang (`portrait`/`landscape`), danh sách font đang dùng, số Heading hiện có & Heading nhận diện được, số bảng/ảnh, trạng thái Header/Footer hiện có và các lỗi cấu trúc đang gặp.

### Bước 2: Định dạng ngay trong 1 lượt
- Mặc định dùng preset `vn-standard`; khi người dùng yêu cầu phong cách **tối giản / hiện đại / gọn nhẹ / bảng kẻ ngang** thì chọn `--preset minimal`. Nếu có yêu cầu chi tiết hơn (font, cỡ chữ, lề, giãn dòng, thụt đầu dòng, kiểu viền bảng, tắt/giữ header/footer...), ánh xạ thẳng sang các cờ tùy biến ở mục 2 và **chạy định dạng xuất file ngay** trong 1 lượt (chỉ hỏi lại trước khi chạy nếu yêu cầu mâu thuẫn hoặc tài liệu có cấu trúc đặc biệt cần xác nhận):
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" -o "tai_lieu_formatted.docx"
```
- Trường hợp chọn phong cách tối giản hiện đại (`minimal`) hoặc kết hợp cờ tùy biến:
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --preset minimal -o "tai_lieu_minimal.docx"
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --font "Arial" --size 12 --line-spacing 1.5 --margins "2,2,2,2" --no-h1-border
```
- Trên AI Agent cục bộ có cài Microsoft Word (Windows) hoặc LibreOffice (`soffice`), nếu người dùng muốn kiểm tra thêm bản PDF thì truyền cờ `--pdf`.

### Bước 3: Báo cáo kết quả, kiểm tra cấu trúc (Audit) & trả file
`format_docx.py` **tự động chạy kiểm tra cấu trúc (audit)** ngay sau khi lưu file và in ra:
- Thống kê section, Heading 1–3, bảng dữ liệu chuẩn hóa, bảng dàn trang được bảo toàn, ảnh đã co giãn, đoạn `JUSTIFY` đã tách ngắt dòng.
- Trạng thái kiểm tra lỗi (`ĐẠT` hoặc danh sách lỗi còn sót nếu có).
- Nếu script chạy bằng động cơ `stdlib` và tài liệu gốc chưa có file XML Header/Footer, thông báo rõ lưu ý này cho người dùng.
- Cuối cùng, **trả/chỉ rõ đường dẫn file `<ten>_formatted.docx`** (trên AI Web hãy trả liên kết tải về từ thư mục đầu ra), tóm tắt ngắn gọn các thay đổi đã áp dụng theo preset đã chọn (`vn-standard` hoặc `minimal`) và gợi ý vài chỉnh sửa nhanh (đổi sang `--preset minimal`, giữ header cũ `--keep-hf`, đổi cỡ chữ/giãn dòng, `--table-borders horizontal`...) nếu người dùng muốn tinh chỉnh thêm.

---

## 4. Các Bất Biến Kỹ Thuật Bảo Toàn Tài Liệu

> **Nguyên tắc cốt lõi — Chỉ định dạng, không thay đổi nội dung (Formatting-Only Invariant):**
> Bộ công cụ chỉ điều chỉnh thuộc tính trình bày OOXML; **tuyệt đối không** sửa ký tự văn bản gốc, không thêm/bịa nội dung vào tài liệu hay Header/Footer, và không xóa đoạn văn bản/dòng trống có sẵn của người dùng:
> - **Heading 1 IN HOA không sửa chữ gốc:** Khi preset hoặc cờ bật `h1_uppercase=True` (`vn-standard`), áp dụng thuộc tính hiển thị `<w:caps/>` (`all_caps=True` trên run, style `Heading 1`, và `TOC 1` khi tài liệu có Mục lục) thay vì chuyển đổi chuỗi `.upper()`, bảo toàn nguyên vẹn từng ký tự `<w:t>`; với `minimal`, giữ nguyên chữ hoa/thường gốc.
> - **Header / Footer an toàn ở chế độ `auto`:** Không tự lấy `Heading 1` ghi vào Header; giữ nguyên mọi Header/Footer đã có nội dung (chỉ đồng bộ font/màu đơn sắc) và chỉ đánh số trang vào Footer đang trống trừ khi người dùng truyền `--header-left`, `--header-right`, `--footer-left`, `--no-header` hoặc `--no-footer`.

1. **Justification Invariant:** Tự động tách `\n` và `<w:br/>` mềm thành các đoạn riêng trong đoạn văn `JUSTIFY` (bỏ qua đoạn có ảnh, field, hyperlink hoặc `w:framePr`) để Word không kéo dãn dòng bất thường.
2. **Unicode 4 vùng + xóa Theme Font:** Gán đủ `w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia` và xóa các thuộc tính `w:*Theme` ẩn để tiếng Việt có dấu hiển thị đồng nhất trên mọi máy.
3. **Bảo vệ trang bìa & `Title`/`Subtitle`:** Không nâng cấp style `Title`/`Subtitle` hoặc nội dung trang bìa section đầu thành `Heading 1/2`; giữ nguyên cỡ chữ lớn căn giữa (`>= 14 pt`); tự cân đối lề trái/phải trang bìa có khung viền `offsetFrom="page"` và neo phần địa điểm & thời gian (VD `"Hà Nội, tháng 12 năm 2026"`) vào chính giữa, sát cạnh dưới trang bìa.
4. **Bảo toàn hướng Ngang, Danh sách & Đánh số trang:** Section đang ở khổ Ngang (`landscape`) được giữ nguyên hướng Ngang và tính riêng bề rộng in cho bảng/ảnh bên trong section đó; đoạn danh sách (`w:numPr`), style list và mục gõ tay (`[1] ...`, `•`, `-`) được giữ nguyên thụt lề phù hợp; các section tiền nội dung được giữ sạch số trang khi section nội dung chính đặt bắt đầu đánh số từ `1` (`w:pgNumType w:start="1"`).
5. **Bảng cố định & chống vỡ trang:** Bảng dữ liệu bật `tblLayout="fixed"`, `tblGrid` và `tcW` (theo dxa, xử lý cả `gridSpan`), lặp tiêu đề `w:tblHeader`, chống ngắt hàng `w:cantSplit`; bảng dàn trang không viền và hộp 1x1 được giữ nguyên.
