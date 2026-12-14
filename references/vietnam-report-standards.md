# Quy Chuẩn Kỹ Thuật Định Dạng Báo Cáo Word (.docx)

Tài liệu tham chiếu chi tiết cho 2 preset chuẩn (`vn-standard` và `minimal`) trong `report_presets.py` cùng các cờ tùy biến trên `format_docx.py`.

---

## 1. Thông Số Các Preset Chuẩn (`vn-standard` & `minimal`)

| Thuộc tính | `vn-standard` *(mặc định)* | `minimal` *(tối giản hiện đại)* |
| :--- | :--- | :--- |
| **Alias hỗ trợ** | `vn`, `standard`, `academic`, `thesis`, `report`, `default` | `min`, `minimalist`, `clean`, `simple` |
| **Khổ giấy** | A4 (`21.0 x 29.7 cm`, bảo toàn trang Ngang `29.7 x 21.0 cm`) | A4 (`21.0 x 29.7 cm`, bảo toàn trang Ngang `29.7 x 21.0 cm`) |
| **Lề (Top / Bottom / Left / Right)** | `2.0 / 2.0 / 3.0 / 2.0 cm` | `2.2 / 2.2 / 2.2 / 2.2 cm` |
| **Bề rộng in khả dụng** | Dọc `16.0 cm` (`9071 dxa`) · Ngang `24.7 cm` | Dọc `16.6 cm` (`9411 dxa`) · Ngang `25.3 cm` |
| **Phông chữ chính & tiêu đề** | `Times New Roman` (đồng bộ 4 vùng Unicode, xóa theme font) | `Arial` (đồng bộ 4 vùng Unicode, xóa theme font) |
| **Phông chữ mã nguồn** | `Consolas` | `Consolas` |
| **Cỡ chữ nội dung** | `13.0 pt`, màu chữ `#1F1F1F` | `11.5 pt`, màu chữ `#1F1F1F` |
| **Giãn dòng & khoảng cách đoạn** | Giãn dòng `1.3`, cách trước `0.0 pt`, cách sau `6.0 pt` | Giãn dòng `1.3`, cách trước `0.0 pt`, cách sau `6.0 pt` |
| **Căn lề & thụt đầu dòng** | `JUSTIFY` (Căn đều 2 bên), thụt đầu dòng `1.0 cm` | `LEFT` (Căn trái), không thụt đầu dòng (`0.0 cm`) |
| **Heading 1** | `15.0 pt`, Bold, IN HOA (`<w:caps/>`), `#002060`, kẻ dưới (`#1F497D`), cách `14/6 pt` *(với `--monochrome`: `#1F1F1F`, tắt kẻ dưới)* | `15.0 pt`, Bold, giữ hoa/thường gốc (`h1_uppercase=False`), `#111111`, không kẻ dưới, cách `16/6 pt` |
| **Heading 2** | `13.5 pt`, Bold, `#1F497D`, cách `11/4 pt` *(đơn sắc: `#1F1F1F`)* | `13.0 pt`, Bold, `#1F1F1F`, cách `12/4 pt` |
| **Heading 3** | `13.0 pt`, Bold Italic, `#2E5A88`, cách `8/3 pt` *(đơn sắc: `#1F1F1F`)* | `12.0 pt`, Bold (không nghiêng), `#333333`, cách `8/2 pt` |
| **Bảng dữ liệu** | Kiểu `grid`: `11.5 pt`, viền 6 hướng `#A6B1C2`, Header nền `#E8EEF5` chữ `#002060` Bold, sọc `#F8FAFC` *(đơn sắc: nền `#F2F2F2`, tắt sọc, viền `#8C8C8C`)* | Kiểu `horizontal` (booktabs): `10.5 pt`, ẩn viền dọc & trái/phải, kẻ ngang trên/dưới bảng và dưới Header `0.75 pt` (`#666666`), kẻ ngang dòng trong `0.5 pt` (`#D9D9D9`), nền trắng `#FFFFFF` không sọc, chữ Header `#111111` Bold |
| **Chú thích & Header/Footer** | Caption `11.5 pt` Italic `#595959` · Header/Footer `10.0 pt` `#595959`, giữ nguyên nội dung cũ và đánh số `Trang X / Y` khi Footer trống | Caption `10.5 pt` Italic `#666666` · Header/Footer `9.5 pt` `#666666`, giữ nguyên nội dung cũ và đánh số `Trang X / Y` khi Footer trống |

---

## 2. Quy Tắc Bảo Toàn Cấu Trúc Tài Liệu Có Sẵn

> **Nguyên tắc cốt lõi — Chỉ định dạng, không thay đổi nội dung:**
> Skill chỉ chuẩn hóa thuộc tính trình bày (typography, lề, giãn dòng, thụt đầu dòng, style, viền/nền bảng, co giãn ảnh) mà không sửa ký tự chữ gốc, không xóa đoạn văn bản hoặc dòng trống có sẵn, và không tự thêm hay ghi đè nội dung Header/Footer ở chế độ mặc định (`header_mode="auto"`). Khi bật `h1_uppercase=True` (`vn-standard`), Heading 1 hiển thị IN HOA bằng thuộc tính OOXML `<w:caps/>` (kể cả style `Heading 1` và `TOC 1` nếu có Mục lục) nên nội dung văn bản gốc được giữ nguyên 100%; với `minimal`, giữ nguyên chữ hoa/thường gốc.

1. **Tự tạo Style thiếu & giữ liên kết Mục lục:**
   - Nếu tài liệu gốc (từ Google Docs, WPS, LibreOffice hoặc chuyển đổi PDF) chưa có Style `Heading 1`, `Heading 2`, `Heading 3`, bộ định dạng tự khởi tạo Style kèm `<w:outlineLvl>` để Word nhận diện đúng trong Navigation Pane và Mục lục.
2. **Bảo vệ trang bìa & `Title`/`Subtitle`:**
   - Các đoạn dùng style `Title`/`Subtitle` hoặc nằm trong section trang bìa đầu tài liệu không bị ép thành `Heading 1/2` và giữ nguyên cỡ chữ lớn, căn giữa.
   - Khi trang bìa dùng khung viền trang (`w:pgBorders` `offsetFrom="page"`), tự động cân đối lề trái/phải đối xứng (giữ nguyên vùng in khả dụng của preset) và thu gọn lề dưới sát viền để nội dung bìa nằm chính giữa khung, đồng thời neo dòng địa điểm & thời gian cuối bìa (`w:framePr`) ở giữa, sát cạnh dưới trang bìa.
   - Bật `different_first_page_header_footer` khi section đầu là trang bìa để Header/Footer không đè lên trang bìa.
3. **Bảo toàn trang Ngang (Landscape), Danh sách & Đánh số trang:**
   - Section đặt khổ Ngang được giữ nguyên hướng Ngang (`29.7 x 21.0 cm`) và tính bề rộng vùng in riêng cho bảng/ảnh thuộc section đó.
   - Đoạn danh sách đánh số hoặc bullet (`w:numPr`), style list và mục gõ tay dạng `[1] ...` hoặc `•`/`-` không bị gán đè `first_line_indent`.
   - Khi tài liệu có section nội dung đặt bắt đầu lại số trang (`w:pgNumType w:start="1"`), các section tiền nội dung (bìa, lời cảm ơn, mục lục) giữ nguyên Header/Footer trống nếu chưa có sẵn chữ.
4. **Bảng biểu & Hình ảnh:**
   - Bảng dữ liệu đặt `w:tblLayout="fixed"`, `w:tblW` khớp vùng in section, lặp hàng tiêu đề `w:tblHeader`, chống cắt hàng `w:cantSplit`, hỗ trợ cả kiểu khung lưới đầy đủ (`grid`, mặc định của `vn-standard`) và kiểu chỉ kẻ ngang booktabs (`horizontal`, mặc định của `minimal`); bảng dàn trang không viền (Quốc hiệu, Chữ ký) và hộp 1x1 được giữ nguyên.
   - Ảnh tràn lề tự thu nhỏ giữ đúng tỷ lệ, căn giữa; chú thích `Bảng X.` phía trên bảng bật `keep_with_next`.
5. **Tùy biến linh hoạt qua CLI:**
   - Khi áp dụng `--size`, các cỡ chữ `Heading 1–3`, bảng và chú thích được dịch chuyển tương ứng để bảo toàn phân cấp thị giác.
   - Hỗ trợ ghi đè `--preset`, `--font`, `--font-body`, `--font-heading`, `--font-mono`, `--margins`, `--line-spacing`, `--space-after`, `--align`, `--indent`, `--h1-uppercase`/`--no-h1-uppercase`, `--h1-border`/`--no-h1-border`, `--monochrome`/`--no-monochrome`, `--table-borders grid|horizontal`, `--header-mode`, `--keep-hf`, `--no-header`, `--no-footer`, `--header-left`, `--header-right`, `--footer-left`, `--skip-first-page-hf`, `--engine`, `--in-place`, `--pdf`.
