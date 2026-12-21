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
| **Căn lề văn xuôi** | `JUSTIFY` (Căn đều 2 bên), thụt đầu dòng `1.0 cm` |
| **Heading 1** | `15.0 pt`, Bold, IN HOA (`<w:caps/>`), `#002060`, kẻ dưới (`#1F497D`), cách `14/6 pt`, tự động sang trang mới từ mục lớn thứ 2 (`<w:pageBreakBefore/>`) *(khi bật `--monochrome`: `#1F1F1F`, mặc định tắt kẻ dưới trừ khi kèm `--h1-border`)* |
| **Heading 2** | `13.5 pt`, Bold, `#1F497D`, cách `11/4 pt` *(đơn sắc: `#1F1F1F`)* |
| **Heading 3** | `13.0 pt`, Bold Italic, `#2E5A88`, cách `8/3 pt` *(đơn sắc: `#1F1F1F`)* |
| **Bảng dữ liệu** | `11.5 pt`, Header nền `#E8EEF5`, chữ `#002060` Bold, xen kẽ `#F8FAFC`, viền `#A6B1C2` *(đơn sắc: nền `#F2F2F2`, chữ `#1F1F1F`, tắt xen kẽ, viền `#8C8C8C`)* |
| **Chú thích & Header/Footer** | Caption `11.5 pt` Italic `#595959` · Header/Footer `10.0 pt` `#595959`, giữ nguyên nội dung tùy chỉnh cũ nếu có; mặc định ẩn trang bìa, đánh số La Mã thường (`i, ii, iii`) ở Footer căn giữa cho phần tiền nội dung (`Mục lục`, `Danh mục`...) và số Ả Rập (`1, 2, 3`) cho nội dung chính (hỗ trợ `--no-frontmatter-roman`, `--page-number-style nd30|thesis`, 6 vị trí Header/Footer và 5 định dạng số trang) |

---

## 2. Quy Tắc Bảo Toàn Cấu Trúc Tài Liệu Có Sẵn

> **Nguyên tắc cốt lõi — Chỉ định dạng, không thay đổi nội dung:**
> Skill chỉ chuẩn hóa thuộc tính trình bày (typography, lề, giãn dòng, thụt đầu dòng, style, viền/nền bảng, co giãn ảnh) mà không sửa ký tự chữ gốc, không xóa đoạn văn bản hoặc dòng trống có sẵn, và không tự thêm chữ tùy chỉnh hay ghi đè nội dung Header/Footer có sẵn ở chế độ mặc định (`header_mode="auto"` — chỉ đánh số trang vào vùng trống hoặc vùng chỉ có số trang cũ). Heading 1 hiển thị IN HOA bằng thuộc tính OOXML `<w:caps/>` (kể cả style `Heading 1` và `TOC 1` nếu có Mục lục) nên nội dung văn bản gốc được giữ nguyên 100%.

1. **Tự tạo Style thiếu, giữ liên kết Mục lục & ngắt trang theo mục lớn:**
   - Nếu tài liệu gốc (từ Google Docs, WPS, LibreOffice hoặc chuyển đổi PDF) chưa có Style `Heading 1`, `Heading 2`, `Heading 3`, bộ định dạng tự khởi tạo Style kèm `<w:outlineLvl>` để Word nhận diện đúng trong Navigation Pane và Mục lục; đồng thời chuẩn hóa style `TOC 1–3` và `TableofFigures` (khi tài liệu có `TOC \c` cho Danh mục bảng biểu/hình ảnh).
   - Mặc định trong `vn-standard`, sau khi kết thúc một mục lớn (`MỤC LỤC`, `DANH MỤC BẢNG BIỂU`, `DANH MỤC HÌNH ẢNH`, `LỜI CẢM ƠN`, `TÓM TẮT`, `Heading 1`, `KẾT LUẬN`, `TÀI LIỆU THAM KHẢO`, `PHỤ LỤC`...), mục lớn tiếp theo trong cùng section tự động bắt đầu ở trang mới bằng thuộc tính `<w:pageBreakBefore/>` (bỏ qua nếu đã có ngắt section hoặc `<w:br w:type="page"/>` ngay trước đó; tắt bằng `--no-section-page-break`).
2. **Bảo vệ trang bìa & `Title`/`Subtitle`:**
   - Các đoạn dùng style `Title`/`Subtitle` hoặc nằm trong section trang bìa đầu tài liệu không bị ép thành `Heading 1/2` và giữ nguyên cỡ chữ lớn, căn giữa.
   - Khi trang bìa dùng khung viền trang (`w:pgBorders` `offsetFrom="page"`), tự động cân đối lề trái/phải đối xứng (giữ nguyên vùng in `16.0 cm`) và thu gọn lề dưới sát viền để nội dung bìa nằm chính giữa khung, đồng thời neo dòng địa điểm & thời gian cuối bìa (`w:framePr`) ở giữa, sát cạnh dưới trang bìa.
   - Bật `different_first_page_header_footer` khi section đầu là trang bìa để Header/Footer không đè lên trang bìa.
3. **Bảo toàn trang Ngang (Landscape), Danh sách & Đánh số trang:**
   - Section đặt khổ Ngang được giữ nguyên hướng Ngang (`29.7 x 21.0 cm`) và tính bề rộng vùng in riêng cho bảng/ảnh thuộc section đó.
   - Đoạn danh sách đánh số hoặc bullet (`w:numPr`), style list và mục gõ tay dạng `[1] ...` hoặc `•`/`-` không bị gán đè `first_line_indent`.
   - Mặc định ở `vn-standard`, phần tiền nội dung đã tách section (`Mục lục`, `Danh mục bảng biểu/hình ảnh`, `Lời cảm ơn`...) được đánh số La Mã thường (`i, ii, iii`) và phần nội dung chính bắt đầu từ `1` (`w:pgNumType w:start="1"`); giữ trống phần tiền nội dung khi bật `--no-frontmatter-roman`, và bỏ `/ Y` nếu phần nội dung kéo dài qua nhiều section phía sau. Không tự chèn thêm section break mới nếu tài liệu gốc gộp chung tiền nội dung và nội dung chính trong cùng 1 section.
   - Với `--page-number-style nd30` (Nghị định 30/2020/NĐ-CP), số trang Ả Rập `13.0 pt` đứng được đặt căn giữa ở Header (không kẻ dưới Header, không chèn trùng xuống Footer) và tự ẩn trang 1 kể cả với file 1 section; chế độ `auto` cũng tự ẩn trang 1 ở file 1 section nếu phát hiện trang bìa + ngắt trang.
4. **Bảng biểu & Hình ảnh:**
   - Bảng dữ liệu đặt `w:tblLayout="fixed"`, `w:tblW` khớp vùng in section, lặp hàng tiêu đề `w:tblHeader`, chống cắt hàng `w:cantSplit`; bảng dàn trang không viền (Quốc hiệu, Chữ ký) và hộp 1x1 được giữ nguyên.
   - Ảnh tràn lề tự thu nhỏ giữ đúng tỷ lệ, căn giữa; chú thích `Bảng X.` phía trên bảng bật `keep_with_next`.
5. **Tùy biến linh hoạt qua CLI:**
   - Khi áp dụng `--size`, các cỡ chữ `Heading 1–3`, bảng và chú thích được dịch chuyển tương ứng để bảo toàn phân cấp thị giác.
   - Hỗ trợ ghi đè `--font`, `--font-body`, `--font-heading`, `--font-mono`, `--margins`, `--line-spacing`, `--space-after`, `--align`, `--indent`, `--h1-uppercase`/`--no-h1-uppercase`, `--h1-border`/`--no-h1-border`, `--section-page-break`/`--no-section-page-break`, `--monochrome`, `--header-mode`, `--keep-hf`, `--no-header`, `--no-footer`, `--header-left`, `--header-right`, `--footer-left`, `--skip-first-page-hf`, `--page-number-style`, `--page-number-pos`, `--page-number-format`, `--page-number-label`, `--page-number-size`, `--page-number-italic`/`--no-page-number-italic`, `--frontmatter-roman`/`--no-frontmatter-roman`, `--page-start-section`, `--no-page-numbers`, `--force-page-numbers`, `--engine`, `--in-place`, `--pdf`.
