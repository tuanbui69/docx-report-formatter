# Quy Chuẩn Kỹ Thuật Định Dạng Báo Cáo Word (.docx) — v1.0.0

Tài liệu tham chiếu chi tiết cho quy chuẩn `vn-standard` (v1.0.0) trong `scripts/report_spec.py`, lõi phân tích `scripts/doc_analyzer.py`, lõi kiểm định `scripts/ooxml_audit.py` và CLI `scripts/format_docx.py`.

---

## 1. Thông Số Quy Chuẩn `vn-standard` (v1.0.0)

| Thuộc tính | Giá trị quy chuẩn (`vn-standard`) |
| :--- | :--- |
| **Khổ giấy & Hướng** | A4 (`21.0 × 29.7 cm`, tự động bảo toàn trang Ngang `29.7 × 21.0 cm`) |
| **Lề (Top / Bottom / Left / Right)** | `2.0 / 2.0 / 3.0 / 2.0 cm` (Header/Footer cách mép `1.25 cm`) |
| **Bề rộng in khả dụng** | Dọc `16.0 cm` (`9071 dxa`) · Ngang `24.7 cm` (`14003 dxa`) |
| **Phông chữ chính & tiêu đề** | `Times New Roman` (đồng bộ 4 vùng Unicode `ascii`/`hAnsi`/`cs`/`eastAsia`, xóa `w:*Theme`, đồng bộ `sz`/`szCs`) |
| **Phông chữ mã nguồn** | `Consolas` (`11.0 pt` trong văn bản, `10.5 pt` trong bảng) |
| **Văn xuôi nội dung** | `13.0 pt`, giãn dòng `1.3`, cách trước `0.0 pt`, cách sau `6.0 pt`, căn đều `JUSTIFY`, thụt đầu dòng `1.0 cm`, màu `#000000` |
| **Heading 1 & Mục lớn không đánh số** | `15.0 pt`, Bold, IN HOA (`<w:caps/>`), **căn giữa (`CENTER`, `--h1-align center\|left`)**, `#000000`, cách `14/6 pt`, mặc định không kẻ dưới (`--h1-border`), tự sang trang mục lớn (`<w:pageBreakBefore/>`, `--no-section-page-break`), `outlineLvl=0` |
| **Heading 2** | `13.5 pt`, Bold, căn trái (`LEFT`), `#000000`, cách `11/4 pt`, `outlineLvl=1` |
| **Heading 3** | `13.0 pt`, Bold Italic, căn trái (`LEFT`), `#000000`, cách `8/3 pt`, `outlineLvl=2` |
| **Heading 4** | `13.0 pt`, Italic (không đậm), căn trái (`LEFT`), `#000000`, cách `6/3 pt`, `outlineLvl=3` |
| **Mục lục (TOC 1–4)** | `TOC 1`: thụt `0 cm`, **Bold**, **IN HOA** (`<w:caps/>`), `13.0 pt` · `TOC 2`: thụt `0.5 cm`, đứng · `TOC 3`: thụt `1.0 cm`, đứng · `TOC 4`: thụt `1.5 cm`, đứng (chuẩn hóa khi file bật cấp 1–4) |
| **Danh mục bảng/hình (`TableofFigures`)** | `13.0 pt`, **chữ đứng** (xóa nghiêng trên cả style lẫn run đã cache), thụt `0 cm`, mỗi danh mục bắt đầu trang mới · Luôn bật `<w:updateFields w:val="true"/>` trong `word/settings.xml` |
| **Bảng dữ liệu** | `11.5 pt`, header nền `#F2F2F2` chữ `#000000` Bold căn giữa, dòng dữ liệu `#FFFFFF` (không kẻ sọc), giữ `JUSTIFY` cột chữ, căn giữa STT/cột ngắn, căn phải số, dọn `tcBorders` xung đột để viền `#808080` (`sz="4"`) hiển thị đủ 4 cạnh + lưới trong, `tblLayout="fixed"`, `tblHeader`, `cantSplit` |
| **Chú thích (`Bảng X.` / `Hình X.`)** | `11.5 pt` Italic `#000000`, căn giữa, giãn dòng `1.15`; `Bảng X.` cách `6/3 pt` kèm `keep_with_next`; `Hình X.` cách `3/8 pt` (hỗ trợ cả chữ thường và trường `SEQ`) |
| **Bảng màu cơ bản 4 màu** | `#000000` (chữ, kẻ H1, viền bìa), `#808080` (viền bảng, kẻ dưới Header, viền đoạn), `#F2F2F2` (nền tiêu đề bảng, shading trung hòa), `#FFFFFF` (nền dòng dữ liệu) — tự động trung hòa màu nổi sẵn có về bảng màu cơ bản |
| **Header / Footer & Đánh số trang** | `10.0 pt` `#000000`, giữ nguyên nội dung Header/Footer tùy chỉnh có sẵn; mặc định Header trống, Footer `vn-footer` (`10.0 pt` nghiêng căn giữa): ẩn trang bìa, tiền nội dung La Mã (`i, ii, iii`), nội dung chính Ả Rập (`1, 2, 3`); hỗ trợ `--page-number-style nd30\|thesis`, 6 vị trí và 5 định dạng |

---

## 2. Quy Tắc Chuẩn Hóa Cấu Trúc An Toàn & Bảo Toàn Tài Liệu

1. **Bảo toàn 100% văn bản gốc:**
   - Không chỉnh sửa ký tự văn bản `<w:t>`, không xóa nội dung và không bịa văn bản vào Header/Footer hoặc thân tài liệu.
   - Heading 1 và `TOC 1` hiển thị IN HOA bằng thuộc tính `<w:caps/>` thay cho `.upper()`.
2. **Tự động tách Section thông minh & idempotent (`--auto-sections`, mặc định bật):**
   - Với tài liệu thực tế gộp chung Bìa, Tiền nội dung (`MỤC LỤC`, `DANH MỤC...`, `LỜI CẢM ƠN`, `TÓM TẮT`) và Nội dung chính trong cùng 1 section, `doc_analyzer.plan_auto_section_splits` tự động chèn Section Break (`nextPage`) tại đúng ranh giới để kích hoạt ẩn số trang bìa, đánh số La Mã (`i, ii, iii`) cho tiền nội dung và đánh số Ả Rập từ `1` cho nội dung chính.
   - Tự động loại bỏ ngắt trang cứng (`<w:br w:type="page"/>` / `<w:pageBreakBefore/>`) dư thừa ngay tại ranh giới tách để không tạo trang trắng.
   - Giữ `<w:pgBorders>` riêng cho section trang bìa; không đụng tới section đã tách hợp lệ hoặc section khổ Ngang; có thể tắt bằng `--no-auto-sections`.
3. **Canonical Style Registry cho Word đa ngôn ngữ:**
   - Ánh xạ mọi `w:styleId` (kể cả ID bản địa hóa của Word tiếng Việt như `Binhthng`, `u1`–`u4`, `Mucluc1`–`3`, `Banghinhminhhoa`, `Tiu`, `Tiuphu`, `LiBang`) theo `<w:name w:val="..."/>` để không tạo style trùng lặp và giữ nguyên liên kết với Mục lục/Danh mục.
4. **Bảo vệ trang bìa & Tùy chọn khung viền (`--cover-border`):**
   - Bảo vệ `Title`/`Subtitle` và các thành phần trong trang bìa (quốc hiệu, tiêu đề, bảng thông tin).
   - Cân đối lề trái/phải đối xứng (`2.5 cm`, vùng in `16.0 cm`) và thu gọn lề trên/dưới khi trang bìa có `<w:pgBorders offsetFrom="page"/>`; neo dòng địa điểm–thời gian sát đáy bằng `w:framePr`.
   - Mặc định không tự vẽ khung bìa nếu file gốc chưa có; bật `--cover-border` để thêm khung viền đôi `#000000` (`sz="12"`, `space="24"`, `offsetFrom="page"`) đúng theo báo cáo mẫu.
5. **Đối xứng tuyệt đối giữa 2 backend & Lưu nguyên tử:**
   - `backend_docx.py` (`python-docx`/`lxml`) và `backend_stdlib.py` (thuần Python `zipfile` + `ElementTree`) chia sẻ 100% quy chuẩn (`report_spec.py`), phân tích (`doc_analyzer.py`) và kiểm định (`ooxml_audit.py`), đồng thời đều ghi tệp nguyên tử qua file tạm (`os.replace`) để an toàn với `--in-place`.
