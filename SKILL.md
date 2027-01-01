---
name: docx-report-formatter
description: >-
  Chuẩn hóa và định dạng tài liệu Microsoft Word (.docx) có sẵn theo quy chuẩn Việt Nam (vn-standard v1.0.0)
  dựa theo báo cáo mẫu: bảo toàn 100% văn bản gốc, tự động tách Section an toàn (Bìa / Tiền nội dung La Mã
  i, ii, iii / Nội dung chính Ả Rập 1, 2, 3), khổ A4 & lề chuẩn (giữ trang Ngang), đồng bộ Times New Roman
  4 vùng Unicode (tương thích Word tiếng Việt), bảng màu cơ bản 4 màu (#000000, #808080, #F2F2F2, #FFFFFF),
  Heading 1–4 (Heading 1 & mục lớn không đánh số căn giữa IN HOA <w:caps/>, tự sang trang <w:pageBreakBefore/>;
  Heading 2–4 căn trái), Mục lục phân cấp (TOC 1 đậm 0cm, TOC 2 0.5cm, TOC 3 1.0cm), Danh mục bảng/hình chữ
  đứng & bật <w:updateFields/>, bảo vệ trang bìa (tùy chọn --cover-border) & danh sách, bảng viền đủ 4 cạnh
  #808080, co giãn ảnh, tách \n trong JUSTIFY, đánh số trang linh hoạt (vn-footer, Nghị định 30, luận văn),
  kiểm tra cấu trúc thống nhất và xuất PDF (--pdf). Chạy đối xứng trên AI Agent cục bộ lẫn AI bản Web.
---

# Định Dạng & Chuẩn Hóa Tài Liệu Word (.docx) — v1.0.0

Skill này phân tích cấu trúc và chuẩn hóa định dạng toàn diện cho tài liệu `.docx` có sẵn bám sát quy chuẩn báo cáo mẫu Việt Nam (`vn-standard`) — vận hành đối xứng trên cả **AI Agent cục bộ** (Antigravity, Claude Code, Codex, Cursor...) lẫn **sandbox của AI bản web** (Gemini Web, ChatGPT Web, Claude Web).

---

## 1. Nhận Diện Môi Trường & Định Vị Script

Trước khi chạy lệnh, xác định vị trí entrypoint `format_docx.py` và file `.docx` của người dùng:

1. **Đường dẫn tới `format_docx.py`** (kiểm tra theo thứ tự ưu tiên):
   - **AI Agent / Kho mã nguồn chuẩn:** `<thư_mục_chứa_SKILL.md>/scripts/format_docx.py`
   - **Gói phẳng cho AI bản web:** `<thư_mục_chứa_SKILL.md>/format_docx.py` hoặc ngay tại `./format_docx.py`
   - **Sandbox upload trên AI bản web:** `/mnt/data/format_docx.py` hoặc `/mnt/user-data/uploads/format_docx.py`
2. **File `.docx` đầu vào & đầu ra:**
   - **AI Agent cục bộ:** Dùng đường dẫn file người dùng chỉ định trong workspace. Mặc định xuất ra `<ten_file>_formatted.docx` ngay cạnh file gốc (không ghi đè trừ khi truyền `--in-place`; cả 2 backend đều lưu nguyên tử qua file tạm).
   - **AI bản web:** Kiểm tra file tải lên trong thư mục hiện tại, `/mnt/data/` (Gemini/ChatGPT) hoặc `/mnt/user-data/uploads/` (Claude Web). Nếu thư mục upload chỉ đọc, `format_docx.py` tự động xuất sang `/mnt/user-data/outputs/<ten>_formatted.docx` (hoặc truyền rõ `-o`).
3. **Trình thông dịch Python & động cơ xử lý:**
   - **Linux / macOS / AI bản web:** `python3` (hoặc `python`).
   - **Windows AI Agent:** `py -3` (hoặc Python trong `.venv` nếu có).
   - **Không cần tự `pip install`:** `format_docx.py` tự động chọn `backend_docx.py` (`python-docx`/`lxml`) nếu sẵn có, hoặc chuyển sang `backend_stdlib.py` (thuần Python, 0 phụ thuộc ngoài) với kết quả đối xứng 100% nhờ dùng chung `report_spec.py`, `doc_analyzer.py` và `ooxml_audit.py`.

---

## 2. Quy Chuẩn Mặc Định (`vn-standard` v1.0.0) & Cờ Tùy Biến

Skill dùng một quy chuẩn thống nhất `vn-standard` bám sát báo cáo mẫu chuẩn:

| Thông số | Giá trị chuẩn (`vn-standard` v1.0.0) |
| :--- | :--- |
| **Khổ giấy & Hướng** | A4 (`21.0 × 29.7 cm`, tự động bảo toàn trang Ngang `29.7 × 21.0 cm`) |
| **Lề trang (T - B - L - R)** | `2.0 - 2.0 - 3.0 - 2.0 cm` (vùng in Dọc `16.0 cm`, Ngang `24.7 cm`) |
| **Phông chữ & Mã nguồn** | `Times New Roman` (4 vùng Unicode, xóa `w:*Theme`, đồng bộ `sz`/`szCs`) · Mã nguồn: `Consolas` |
| **Văn xuôi** | `13.0 pt`, giãn dòng `1.3`, cách đoạn sau `6.0 pt`, thụt đầu dòng `1.0 cm`, `JUSTIFY`, `#000000` |
| **Heading 1–4 & Mục lớn** | **H1** `15 pt` Bold `<w:caps/>` **căn giữa** (`--h1-align center\|left`), không kẻ dưới mặc định (`--h1-border`), tự sang trang mục lớn (`<w:pageBreakBefore/>`); các mục lớn không đánh số (`MỤC LỤC`, `DANH MỤC...`, `LỜI CẢM ƠN`, `TÓM TẮT`, `KẾT LUẬN`, `TÀI LIỆU THAM KHẢO`, `PHỤ LỤC`...) cũng căn giữa & sang trang mới · **H2** `13.5 pt` Bold căn trái · **H3** `13 pt` Bold Italic căn trái · **H4** `13 pt` Italic căn trái |
| **Mục lục & Danh mục** | `TOC 1` thụt `0 cm` **in đậm IN HOA**; `TOC 2` thụt `0.5 cm` đứng; `TOC 3` thụt `1.0 cm` đứng (`TOC 4` `1.5 cm` khi tài liệu bật cấp 4) · `TableofFigures` (Danh mục bảng/hình) **chữ đứng** (không nghiêng), mỗi danh mục bắt đầu trang mới · Luôn bật `<w:updateFields w:val="true"/>` trong `settings.xml` |
| **Phân vùng Section & Bìa** | Mặc định tự tách Section Break (`nextPage`) an toàn & idempotent tách **Bìa / Tiền nội dung (`i, ii, iii`) / Nội dung chính (`1, 2, 3`)** trên file 1-section (`--no-auto-sections` để tắt); bảo vệ bố cục bìa & neo dòng địa điểm–thời gian sát đáy; chuẩn hóa khung viền `#000000` nếu có sẵn (tùy chọn `--cover-border` để tự vẽ khung đôi) |
| **Bảng & Chú thích** | `11.5 pt`, header nền `#F2F2F2` chữ `#000000` Bold căn giữa, dữ liệu `#FFFFFF` (`JUSTIFY` cột chữ, căn giữa STT, căn phải số), viền `#808080` đủ 4 cạnh + lưới trong, lặp tiêu đề `tblHeader`, chống vỡ dòng `cantSplit` · Caption `11.5 pt` Italic `#000000` (`Bảng X.` bật `keep_with_next`) |
| **Bảng màu 4 màu** | `#000000` (chữ/kẻ H1/viền bìa), `#808080` (viền bảng/Header/đoạn), `#F2F2F2` (nền tiêu đề bảng/shading), `#FFFFFF` (nền dữ liệu) — tự trung hòa màu nổi về bảng màu cơ bản |
| **Header / Footer** | `10.0 pt`, `#000000`, mặc định Header trống (bảo toàn Header/Footer tùy chỉnh có sẵn); Footer đánh số căn giữa `10 pt` nghiêng: ẩn trang bìa, tiền nội dung La Mã (`i, ii, iii`), nội dung chính Ả Rập (`1, 2, 3`) |

### Các cờ tùy biến ghi đè (khi người dùng có yêu cầu riêng)
- **Font & cỡ chữ:** `--font "Arial"`, `--font-body "..."`, `--font-heading "..."`, `--font-mono "..."`, `--size 12`
- **Lề & giãn cách:** `--margins "2.0"` hoặc `--margins "2.0,2.0,3.0,2.0"` (`Top,Bottom,Left,Right` cm), `--line-spacing 1.5`, `--space-after 6`, `--align justify|left`, `--indent 1.0`
- **Tiêu đề, Ngắt trang & Cấu trúc:** `--h1-align center|left`, `--no-h1-uppercase` / `--h1-uppercase`, `--h1-border` / `--no-h1-border`, `--no-section-page-break` / `--section-page-break`, `--no-auto-sections` / `--auto-sections`, `--cover-border` / `--no-cover-border`, `--no-detect-headings`
- **Header / Footer:** `--keep-hf`, `--no-header`, `--no-footer`, `--header-mode auto|keep|none`, `--header-left "..."`, `--header-right "..."`, `--footer-left "..."`, `--skip-first-page-hf auto|always|never`
- **Đánh số trang:** `--page-number-style vn-footer|nd30|thesis`, `--page-number-pos footer-right|footer-center|footer-left|header-center|header-right|header-left|none`, `--page-number-format page-of-total|page|number|x-of-y|dash`, `--page-number-label "Trang"`, `--page-number-size 12`, `--page-number-italic` / `--no-page-number-italic`, `--frontmatter-roman` / `--no-frontmatter-roman`, `--page-start-section <idx>`, `--no-page-numbers`, `--force-page-numbers`
- **Luồng xử lý & Xuất bản:** `-o` / `--output <duong_dan>`, `--in-place`, `--preset vn-standard`, `--engine auto|python-docx|stdlib`, `--pdf [duong_dan]`, `--no-update-docx`

---

## 3. Quy Trình Thực Thi 3 Bước

Gọi `<FORMAT_SCRIPT>` là đường dẫn tới `format_docx.py` đã định vị ở mục 1, và `<PYTHON>` là `py -3` (Windows) hoặc `python3` (Linux/macOS/Web).

### Bước 1: Phân tích cấu trúc tài liệu (`--inspect`)
Luôn chạy phân tích trước để đọc hiện trạng mà không làm thay đổi file:
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --inspect
```
Kết quả JSON trả về (đồng nhất 100% giữa 2 engine, hỗ trợ cả `styleId` bản địa hóa của Word tiếng Việt): danh sách section & hướng trang, lề, `pg_num_type`, trạng thái Header/Footer, phông chữ, thống kê Heading 1–4, bảng/ảnh, danh sách vị trí dự kiến tự tách Section (`planned_auto_splits`), trạng thái `update_fields_enabled` và các lỗi cấu trúc (`issues`).

### Bước 2: Định dạng ngay trong 1 lượt
- Mặc định luôn dùng `vn-standard`. Nếu người dùng nêu yêu cầu riêng (font, cỡ chữ, lề, căn trái H1 `--h1-align left`, vẽ khung bìa `--cover-border`, đánh số Nghị định 30 `--page-number-style nd30`, giữ header cũ `--keep-hf`, tắt tự tách section `--no-auto-sections`...), ánh xạ thẳng sang các cờ tương ứng và **chạy định dạng xuất file ngay**:
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" -o "tai_lieu_formatted.docx"
```
- Ví dụ tùy chỉnh thường gặp:
```bash
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --cover-border --h1-align left
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --page-number-style nd30
<PYTHON> "<FORMAT_SCRIPT>" "tai_lieu.docx" --font "Arial" --size 12 --line-spacing 1.5 --margins "2,2,2,2"
```
- **Kiểm chứng trực quan trên AI Agent cục bộ (khi người dùng yêu cầu hoặc với báo cáo dài/phức tạp có bìa, Mục lục, trang Ngang):** truyền thêm `--pdf` để Word COM (tự cập nhật `TablesOfContents` & `TablesOfFigures`) hoặc LibreOffice xuất PDF; sau đó đọc kiểm tra nhanh các trang chính (trang bìa, Mục lục, trang nội dung có bảng/hình, trang Ngang) bằng công cụ đọc PDF để bảo đảm không có trang trắng, vỡ bố cục hay lệch viền trước khi bàn giao.

### Bước 3: Báo cáo kết quả kiểm định (`audit`) & trả file
`format_docx.py` tự động chạy `ooxml_audit.audit_docx` sau khi lưu nguyên tử và in thống kê đầy đủ (`auto_section_splits`, `headings_promoted`, `section_page_breaks`, `justified_splits`, `tables_formatted`, `images_resized`, `update_fields_enabled`, `warnings` và trạng thái `ĐẠT` / danh sách lỗi).
- Trả rõ đường dẫn file `<ten>_formatted.docx` (và file `.pdf` nếu có; trên AI Web trả liên kết tải về từ thư mục đầu ra).
- Tóm tắt ngắn gọn các thay đổi chính đã áp dụng và gợi ý tùy chọn tinh chỉnh nhanh (`--h1-align left`, `--cover-border`, `--no-auto-sections`, `--no-section-page-break`, `--page-number-style nd30|thesis`, `--keep-hf`, `--h1-border`...) nếu người dùng muốn điều chỉnh thêm.

---

## 4. Các Bất Biến Bảo Toàn Tài Liệu

> **Nguyên tắc cốt lõi — Bảo toàn 100% văn bản gốc & Chuẩn hóa cấu trúc an toàn:**
> Công cụ **tuyệt đối không** sửa ký tự văn bản gốc, không bịa nội dung vào tài liệu hay Header/Footer, và không xóa văn bản của người dùng. Thao tác cấu trúc tự động duy nhất được bật mặc định là chèn Section Break (`nextPage`) tách Bìa / Tiền nội dung / Nội dung chính trên file chưa tách đủ (idempotent, tắt bằng `--no-auto-sections`).

1. **Canonical Style Registry (Tương thích Word tiếng Việt & đa ngôn ngữ):** Mọi thao tác đọc/cập nhật style (`Normal`, `Heading 1–4`, `TOC 1–4`, `TableofFigures`, `Title`, `Subtitle`, `Table Grid`) đều ánh xạ qua tên chuẩn `<w:name w:val="..."/>` nên hoạt động chính xác với cả file có `styleId` bản địa hóa (`Binhthng`, `u1`..`u4`, `Mucluc1`, `Banghinhminhhoa`, `LiBang`, `Tiu`).
2. **Heading 1 IN HOA không sửa chữ gốc (`<w:caps/>`):** Áp dụng `<w:caps/>` trên run, style `Heading 1` và `TOC 1`, giữ nguyên 100% ký tự `<w:t>`.
3. **Justification Invariant:** Tách `\n` và `<w:br/>` mềm trong đoạn `JUSTIFY` (bỏ qua ảnh, field, hyperlink, `framePr`; giữ `sectPr` trên đoạn cuối sau khi tách).
4. **Unicode 4 vùng + `sz`/`szCs` + xóa Theme Font:** Gán đủ `ascii`, `hAnsi`, `cs`, `eastAsia`, xóa `w:*Theme` và đồng bộ `w:sz`/`w:szCs`.
5. **Tự động tách Section không sinh trang trắng:** Khi tách ranh giới Bìa / Tiền nội dung / Nội dung chính, tự động dọn ngắt trang cứng dư thừa tại ranh giới, giữ `<w:pgBorders>` riêng cho trang bìa và không chạm tới section đã tách sẵn hoặc trang Ngang.
6. **Bảng cố định, viền đủ 4 cạnh & Lưu nguyên tử:** Dọn `tcBorders` xung đột để viền `#808080` hiển thị đầy đủ 4 cạnh + lưới trong; bật `tblLayout="fixed"`, `tblHeader`, `cantSplit`; giữ bảng dàn trang không viền & hộp `1×1`; ghi file qua tệp tạm rồi thay thế nguyên tử (`os.replace`).
