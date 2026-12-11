# Quy Chuẩn Kỹ Thuật Định Dạng Báo Cáo Word (.docx)

Tài liệu tham chiếu chi tiết cho preset duy nhất `vn-standard` trong `report_presets.py` và các cờ tùy biến trên `format_docx.py`.

---

## 1. Thông Số Preset Chuẩn `vn-standard`

| Thuộc tính | Giá trị quy chuẩn (`vn-standard`) |
| :--- | :--- |
| **Khổ giấy** | A4 (`21.0 x 29.7 cm`, tự động bảo toàn trang Ngang `29.7 x 21.0 cm`) |
| **Lề (Top / Bottom / Left / Right)** | `2.0 / 2.0 / 3.0 / 2.0 cm` |
| **Bề rộng in khả dụng** | Dọc `16.0 cm` (`9071 dxa`) · Ngang `24.7 cm` |
| **Phông chữ chính & tiêu đề** | `Times New Roman` (đồng bộ 4 vùng Unicode, xóa theme font ẩn) |
| **Phông chữ mã nguồn** | `Consolas` |
| **Cỡ chữ nội dung** | `13.0 pt`, màu chữ `#1F1F1F` |
| **Giãn dòng & khoảng cách đoạn** | Giãn dòng `1.3`, cách trước `0.0 pt`, cách sau `6.0 pt` |
| **Căn lề văn xuôi** | `JUSTIFY` (Căn đều 2 bên), thụt đầu dòng `0.0 cm` |
| **Heading 1** | `15.0 pt`, Bold, IN HOA, `#002060`, kẻ dưới (`#1F497D`), cách `14/6 pt` |
| **Heading 2** | `13.5 pt`, Bold, `#1F497D`, cách `11/4 pt` |
| **Heading 3** | `13.0 pt`, Bold Italic, `#2E5A88`, cách `8/3 pt` |
| **Bảng dữ liệu** | `11.5 pt`, Header nền `#E8EEF5`, chữ `#002060` Bold, xen kẽ `#F8FAFC`, viền `#A6B1C2` |
| **Chú thích & Header/Footer** | Caption `11.5 pt` Italic `#595959` · Header/Footer `10.0 pt` `#595959`, `Trang X / Y` |

---

## 2. Quy Tắc Bảo Toàn Cấu Trúc Tài Liệu Có Sẵn

1. **Tự tạo Style thiếu & giữ liên kết Mục lục:**
   - Nếu tài liệu gốc (từ Google Docs, WPS, LibreOffice hoặc chuyển đổi PDF) chưa có Style `Heading 1`, `Heading 2`, `Heading 3`, bộ định dạng tự khởi tạo Style kèm `<w:outlineLvl>` để Word nhận diện đúng trong Navigation Pane và Mục lục.
2. **Bảo vệ trang bìa & `Title`/`Subtitle`:**
   - Các đoạn dùng style `Title`/`Subtitle` hoặc nằm trong section trang bìa đầu tài liệu không bị ép thành `Heading 1/2` và giữ nguyên cỡ chữ lớn, căn giữa.
   - Bật `different_first_page_header_footer` khi section đầu là trang bìa để Header/Footer không đè lên trang bìa.
3. **Bảo toàn trang Ngang (Landscape) & Danh sách (`numPr`):**
   - Section đặt khổ Ngang được giữ nguyên hướng Ngang (`29.7 x 21.0 cm`) và tính bề rộng vùng in riêng cho bảng/ảnh thuộc section đó.
   - Đoạn danh sách đánh số hoặc bullet (`w:numPr`) không bị gán đè `first_line_indent`.
4. **Bảng biểu & Hình ảnh:**
   - Bảng dữ liệu đặt `w:tblLayout="fixed"`, `w:tblW` khớp vùng in section, lặp hàng tiêu đề `w:tblHeader`, chống cắt hàng `w:cantSplit`; bảng dàn trang không viền (Quốc hiệu, Chữ ký) và hộp 1x1 được giữ nguyên.
   - Ảnh tràn lề tự thu nhỏ giữ đúng tỷ lệ, căn giữa; chú thích `Bảng X.` phía trên bảng bật `keep_with_next`.
5. **Tùy biến linh hoạt qua CLI:**
   - Khi áp dụng `--size`, các cỡ chữ `Heading 1–3`, bảng và chú thích được dịch chuyển tương ứng để bảo toàn phân cấp thị giác.
   - Hỗ trợ ghi đè `--font`, `--margins`, `--line-spacing`, `--align`, `--indent`, `--no-h1-uppercase`, `--no-h1-border`, `--keep-hf`, `--no-header`, `--no-footer`.
