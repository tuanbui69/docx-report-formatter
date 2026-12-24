---
name: docx-report-formatter
description: >-
  Chuẩn hóa và định dạng tài liệu Microsoft Word (.docx) có sẵn theo quy chuẩn Việt Nam (vn-standard):
  chỉ định dạng tuyệt đối không sửa nội dung gốc, khổ A4 & lề chuẩn (bảo toàn trang ngang), đồng bộ
  font Unicode 4 vùng (Times New Roman), bảng màu cơ bản 4 màu (#000000, #808080, #F2F2F2, #FFFFFF, tự
  trung hòa màu nổi), nhận diện/tạo Style Heading 1-3 (<w:caps/>), tự sang trang mục lớn
  (<w:pageBreakBefore/>), chuẩn hóa Mục lục/Danh mục (TOC/TableofFigures) & chú thích SEQ, bảo vệ khung
  trang bìa & danh sách, căn chỉnh bảng biểu & co giãn ảnh vừa vùng in, tách lỗi giãn chữ (\n trong
  JUSTIFY), bảo toàn Header/Footer & đánh số trang linh hoạt (mặc định La Mã tiền nội dung & Ả Rập nội
  dung chính, Nghị định 30, luận văn), kèm kiểm tra cấu trúc tự động và xuất PDF (--pdf). Tương thích cả
  AI Agent cục bộ (Antigravity, Claude Code, Codex, Cursor) lẫn AI bản web (Gemini Web, ChatGPT Web,
  Claude Web) nhờ động cơ dự phòng Python thuần hỗ trợ đầy đủ XML Header/Footer.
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
   - **Không cần tự `pip install`:** `format_docx.py` ưu tiên dùng `python-docx` nếu môi trường đã có sẵn; nếu thiếu hoặc bị chặn mạng, script **tự động chuyển sang `stdlib_fallback.py` (thuần Python)** để xử lý toàn bộ định dạng lõi, bảng/ảnh và tạo mới Header/Footer/đánh số trang trên XML.

---

## 2. Quy Chuẩn Mặc Định (`vn-standard`) & Cờ Tùy Biến

Skill sử dụng **một preset chuẩn duy nhất** `vn-standard` cho báo cáo và tài liệu Word tại Việt Nam:

| Thông số | Giá trị chuẩn (`vn-standard`) |
| :--- | :--- |
| **Khổ giấy & Hướng** | A4 (`21.0 x 29.7 cm`, tự động bảo toàn trang Ngang `29.7 x 21.0 cm`) |
| **Lề trang (T - B - L - R)** | `2.0 - 2.0 - 3.0 - 2.0 cm` (bề rộng vùng in Dọc `16.0 cm`, Ngang `24.7 cm`) |
| **Phông chữ** | `Times New Roman` (đồng bộ 4 vùng Unicode) · Mã nguồn: `Consolas` |
| **Văn xuôi** | `13.0 pt`, giãn dòng `1.3`, cách đoạn sau `6.0 pt`, thụt đầu dòng `1.0 cm`, căn đều `JUSTIFY`, màu `#000000` |
| **Heading 1 / 2 / 3** | H1 `15 pt` Bold `<w:caps/>` (hiển thị IN HOA, giữ nguyên chữ gốc) `#000000` (mặc định không kẻ dưới, bật bằng `--h1-border`), mục lớn tiếp theo sang trang mới (`<w:pageBreakBefore/>`) · H2 `13.5 pt` Bold `#000000` · H3 `13 pt` Bold Italic `#000000` |
| **Bảng & Chú thích** | `11.5 pt`, header nền `#F2F2F2` chữ `#000000` Bold, nền dòng dữ liệu `#FFFFFF` (không kẻ sọc), viền `#808080` · Caption `11.5 pt` Italic `#000000` |
| **Màu sắc** | Bảng màu cơ bản 4 màu (`#000000`, `#808080`, `#F2F2F2`, `#FFFFFF`), tự động trung hòa màu nổi có sẵn (khung bìa, tiêu đề, viền/nền đoạn, bảng dàn trang, Header/Footer) về bảng màu cơ bản |
| **Header / Footer** | `10.0 pt`, chữ `#000000`, giữ nguyên nội dung Header/Footer có sẵn (không tự chèn tiêu đề chương); mặc định ẩn trang bìa, đánh số La Mã (`i, ii, iii`) cho tiền nội dung và Ả Rập (`1, 2, 3`) cho nội dung chính căn giữa ở Footer (`10 pt` nghiêng, `#000000`) khi Footer trống hoặc chỉ có số trang cũ (trừ `--no-footer`, `--no-frontmatter-roman`) |

### Các cờ tùy biến ghi đè (khi người dùng có yêu cầu riêng)
- **Font & cỡ chữ:** `--font "Arial"`, `--font-body "..."`, `--font-heading "..."`, `--font-mono "..."`, `--size 12`
- **Lề & giãn cách:** `--margins "2.0"` hoặc `--margins "2.0,2.0,3.0,2.0"` (`Top,Bottom,Left,Right` cm), `--line-spacing 1.5`, `--space-after 6`, `--align justify|left`, `--indent 1.0`
- **Tiêu đề Heading:** `--no-h1-uppercase` / `--h1-uppercase`, `--h1-border` / `--no-h1-border` (bật/tắt đường kẻ dưới H1, mặc định tắt), `--no-section-page-break` / `--section-page-break` (tắt/bật sang trang mới sau mỗi mục lớn: Mục lục, Danh mục, Heading 1...), `--no-detect-headings`
- **Header / Footer:** `--keep-hf` (giữ nguyên nội dung cũ, chỉ đồng bộ font), `--no-header`, `--no-footer`, `--header-mode auto|keep|none`, `--header-left "..."`, `--header-right "..."`, `--footer-left "..."`, `--skip-first-page-hf auto|always|never`
- **Đánh số trang:** `--page-number-style vn-footer|nd30|thesis` (`vn-footer`: Footer giữa `10pt` nghiêng, tiền nội dung La Mã `i, ii, iii`, nội dung chính từ `1`; `nd30`: Header giữa `13pt` đứng theo Nghị định 30, ẩn trang 1; `thesis`: Footer giữa `12pt` đứng, tiền nội dung La Mã `i, ii, iii`, nội dung chính từ `1`), `--page-number-pos footer-right|footer-center|footer-left|header-center|header-right|header-left|none`, `--page-number-format page-of-total|page|number|x-of-y|dash`, `--page-number-label "Trang"`, `--page-number-size 12`, `--page-number-italic` / `--no-page-number-italic`, `--frontmatter-roman` / `--no-frontmatter-roman` (mặc định bật với `vn-standard`, truyền `--no-frontmatter-roman` để giữ trống tiền nội dung), `--page-start-section <idx>` (0-based khớp `--inspect`), `--no-page-numbers`, `--force-page-numbers`
- **Luồng xử lý & Xuất bản:** `-o` / `--output <duong_dan>`, `--in-place` (ghi đè file gốc), `--preset vn-standard`, `--engine auto|python-docx|stdlib`, `--pdf [duong_dan]` (xuất thêm PDF qua Word COM hoặc LibreOffice), `--no-update-docx`

---

## 3. Quy Trình Thực Thi 3 Bước

Gọi `<FORMAT_SCRIPT>` là đường dẫn tới `format_docx.py` đã định vị ở mục 1 (VD: `"<skill_dir>/scripts/format_docx.py"` hoặc `format_docx.py`), và `<PYTHON>` là `py -3` (Windows) hoặc `python3` (Linux/macOS/Web).

### Bước 1: Phân tích cấu trúc tài liệu (`--inspect`)
Luôn chạy kiểm tra cấu trúc trước để nắm hiện trạng file `.docx` mà không làm thay đổi file:
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --inspect
```
Kết quả JSON trả về cho biết: số section & hướng trang (`portrait`/`landscape`), cấu hình số trang (`pg_num_type`, `different_first_page`, `header_state`, `footer_state`, `has_page_number_field`), danh sách font đang dùng, số Heading hiện có & Heading nhận diện được, số bảng/ảnh, trạng thái Header/Footer hiện có và các lỗi cấu trúc đang gặp.

### Bước 2: Định dạng ngay trong 1 lượt
- Mặc định luôn dùng preset `vn-standard`. Nếu người dùng nêu yêu cầu cụ thể (font, cỡ chữ, lề, giãn dòng, thụt đầu dòng, kiểu/vị trí đánh số trang, tắt/giữ header/footer...), ánh xạ thẳng sang các cờ tùy biến tương ứng ở mục 2 và **chạy định dạng xuất file ngay** trong 1 lượt (chỉ hỏi lại trước khi chạy nếu yêu cầu mâu thuẫn hoặc tài liệu có cấu trúc đặc biệt cần xác nhận):
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" -o "tai_lieu_formatted.docx"
```
- Trường hợp có yêu cầu tùy chỉnh thêm (VD đổi font/lề, hoặc đánh số trang theo Nghị định 30 / luận văn):
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --font "Arial" --size 12 --line-spacing 1.5 --margins "2,2,2,2" --h1-border
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --page-number-style nd30
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --page-number-style thesis
```
- Trên AI Agent cục bộ có cài Microsoft Word (Windows) hoặc LibreOffice (`soffice`), nếu người dùng muốn kiểm tra thêm bản PDF thì truyền cờ `--pdf`.

### Bước 3: Báo cáo kết quả, kiểm tra cấu trúc (Audit) & trả file
`format_docx.py` **tự động chạy kiểm tra cấu trúc (audit)** ngay sau khi lưu file và in ra:
- Thống kê section, Heading 1–3, bảng dữ liệu chuẩn hóa, bảng dàn trang được bảo toàn, ảnh đã co giãn, đoạn `JUSTIFY` đã tách ngắt dòng.
- Trạng thái kiểm tra lỗi (`ĐẠT` hoặc danh sách lỗi còn sót nếu có) và các cảnh báo (`warnings`, VD bỏ qua vùng Header/Footer có chữ tùy chỉnh nếu chưa bật `--force-page-numbers`).
- Cuối cùng, **trả/chỉ rõ đường dẫn file `<ten>_formatted.docx`** (trên AI Web hãy trả liên kết tải về từ thư mục đầu ra), tóm tắt ngắn gọn các thay đổi đã áp dụng theo chuẩn `vn-standard` và gợi ý vài chỉnh sửa nhanh (giữ header cũ `--keep-hf`, đổi style đánh số trang `--page-number-style nd30|thesis`, tắt ngắt trang mục lớn `--no-section-page-break`, tắt số La Mã tiền nội dung `--no-frontmatter-roman`, đổi cỡ chữ/giãn dòng, bật kẻ dưới H1 `--h1-border`...) nếu người dùng muốn tinh chỉnh thêm.

---

## 4. Các Bất Biến Kỹ Thuật Bảo Toàn Tài Liệu

> **Nguyên tắc cốt lõi — Chỉ định dạng, không thay đổi nội dung (Formatting-Only Invariant):**
> Bộ công cụ chỉ điều chỉnh thuộc tính trình bày OOXML; **tuyệt đối không** sửa ký tự văn bản gốc, không thêm/bịa nội dung vào tài liệu hay Header/Footer, và không xóa đoạn văn bản/dòng trống có sẵn của người dùng:
> - **Heading 1 IN HOA không sửa chữ gốc:** Áp dụng thuộc tính hiển thị `<w:caps/>` (`all_caps=True` trên run, style `Heading 1`, và `TOC 1` khi tài liệu có Mục lục) thay vì chuyển đổi chuỗi `.upper()`, bảo toàn nguyên vẹn từng ký tự `<w:t>`.
> - **Header / Footer an toàn ở chế độ `auto`:** Không tự lấy `Heading 1` ghi vào Header; giữ nguyên mọi Header/Footer đã có chữ tùy chỉnh (chỉ đồng bộ font & trung hòa màu nổi về bảng màu cơ bản) và chỉ chèn/cập nhật số trang vào vùng trống hoặc vùng chỉ chứa số trang cũ (`page_number_only`) trừ khi người dùng truyền `--force-page-numbers`, `--header-left`, `--header-right`, `--footer-left`, `--no-header` hoặc `--no-footer`.

1. **Justification Invariant:** Tự động tách `\n` và `<w:br/>` mềm thành các đoạn riêng trong đoạn văn `JUSTIFY` (bỏ qua đoạn có ảnh, field, hyperlink hoặc `w:framePr`) để Word không kéo dãn dòng bất thường.
2. **Unicode 4 vùng + xóa Theme Font:** Gán đủ `w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia` và xóa các thuộc tính `w:*Theme` ẩn để tiếng Việt có dấu hiển thị đồng nhất trên mọi máy.
3. **Bảo vệ trang bìa & `Title`/`Subtitle`:** Không nâng cấp style `Title`/`Subtitle` hoặc nội dung trang bìa section đầu thành `Heading 1/2`; giữ nguyên cỡ chữ lớn căn giữa (`>= 14 pt`); tự cân đối lề trái/phải trang bìa có khung viền `offsetFrom="page"` và neo phần địa điểm & thời gian (VD `"Hà Nội, tháng 12 năm 2026"`) vào chính giữa, sát cạnh dưới trang bìa.
4. **Bảo toàn hướng Ngang, Danh sách, Ngắt trang mục lớn & Đánh số trang:** Section đang ở khổ Ngang (`landscape`) được giữ nguyên hướng Ngang và tính riêng bề rộng in cho bảng/ảnh bên trong section đó; đoạn danh sách (`w:numPr`), style list và mục gõ tay (`[1] ...`, `•`, `-`) được giữ nguyên thụt lề phù hợp; mục lớn tiếp theo trong cùng section (`MỤC LỤC`, `DANH MỤC BẢNG BIỂU`, `DANH MỤC HÌNH ẢNH`, `Heading 1`, `TÀI LIỆU THAM KHẢO`...) tự động bắt đầu ở trang mới bằng `<w:pageBreakBefore/>` (trừ khi đã có ngắt trang/ngắt section ngay trước đó hoặc tắt bằng `--no-section-page-break`); tự ẩn số trang ở trang 1 với `nd30` hoặc file 1 section có trang bìa + ngắt trang, hỗ trợ La Mã (`i, ii, iii`) cho tiền nội dung và `start="1"` ở section nội dung chính.
5. **Bảng cố định & chống vỡ trang:** Bảng dữ liệu bật `tblLayout="fixed"`, `tblGrid` và `tcW` (theo dxa, xử lý cả `gridSpan`), lặp tiêu đề `w:tblHeader`, chống ngắt hàng `w:cantSplit`; bảng dàn trang không viền và hộp 1x1 được giữ nguyên.
