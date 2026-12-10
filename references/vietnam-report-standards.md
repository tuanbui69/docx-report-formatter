# Quy Chuẩn Kỹ Thuật Trình Bày Báo Cáo Word (.docx)

Tài liệu tham chiếu chi tiết cho 3 preset tích hợp trong `report_presets.py`.

---

## 1. So Sánh 3 Preset Chuẩn

| Thuộc tính | `vn-standard` (Mặc định) | `modern` | `vn-admin` |
| :--- | :--- | :--- | :--- |
| **Khổ giấy** | A4 Portrait (`21.0 x 29.7 cm`) | A4 Portrait (`21.0 x 29.7 cm`) | A4 Portrait (`21.0 x 29.7 cm`) |
| **Lề (Top / Bottom / Left / Right)** | `2.0 / 2.0 / 3.0 / 2.0 cm` | `2.2 / 2.2 / 2.2 / 2.2 cm` | `2.0 / 2.0 / 3.0 / 2.0 cm` |
| **Bề rộng in khả dụng** | `16.0 cm` (`9071 dxa`) | `16.6 cm` (`9411 dxa`) | `16.0 cm` (`9071 dxa`) |
| **Phông chữ chính** | `Times New Roman` | `Calibri` | `Times New Roman` |
| **Phông chữ mã nguồn** | `Consolas` | `Consolas` | `Consolas` |
| **Cỡ chữ nội dung** | `13.0 pt` | `11.0 pt` | `13.5 pt` |
| **Giãn dòng (Line Spacing)** | `1.3` | `1.25` | `1.3` |
| **Căn lề văn xuôi** | `JUSTIFY` (Căn đều 2 bên) | `LEFT` (Căn trái) | `JUSTIFY` (Thụt đầu dòng `1.0 cm`) |
| **Heading 1** | `15 pt`, Bold, IN HOA, `#002060`, kẻ dưới | `16 pt`, Bold, `#0F4C81`, kẻ dưới | `14 pt`, Bold, IN HOA, `#002060` |
| **Heading 2** | `13.5 pt`, Bold, `#1F497D` | `13 pt`, Bold, `#1E3A5F` | `13.5 pt`, Bold, `#1F497D` |
| **Heading 3** | `13 pt`, Bold Italic, `#2E5A88` | `11.5 pt`, Bold, `#0D9488` | `13.5 pt`, Bold Italic, `#2E5A88` |
| **Bảng - Header** | Nền `#E8EEF5`, chữ `#002060` Bold | Nền `#0F4C81`, chữ `#FFFFFF` Bold | Nền `#E8EEF5`, chữ `#002060` Bold |
| **Kiểu mở đầu** | Trang bìa viền kép + Section riêng | Trang bìa dải màu trên + Section riêng | Bảng Quốc hiệu & Tiêu ngữ (NĐ 30) |

---

## 2. Cấu Trúc Phân Section (Trang Bìa & Nội Dung)

Với `vn-standard` và `modern` khi có trang bìa (`cover: true`):
- **Section 0 (Trang bìa):**
  - Với `vn-standard`: bật khung viền trang kép `<w:pgBorders w:val="double" w:sz="12" w:space="24" w:color="002060"/>`.
  - Không có Header/Footer.
- **Section 1 (Mục lục + Nội dung báo cáo):**
  - Xóa hoàn toàn `pgBorders` để nội dung không bị dính viền trang bìa.
  - `header.is_linked_to_previous = False` và `footer.is_linked_to_previous = False`.
  - Bắt đầu đánh số trang lại từ `1` (`<w:pgNumType w:start="1"/>`).
  - Header hiển thị tên báo cáo rút gọn bên trái + mã tài liệu bên phải, có đường kẻ mảnh `#A6B1C2`/`#CBD5E1`.
  - Footer hiển thị tên đơn vị bên trái + `Trang {PAGE} / {NUMPAGES}` (hoặc `Page {PAGE} / {NUMPAGES}`) căn phải.

---

## 3. Quy Tắc Bảng Biểu & Hình Ảnh

1. **Bảng dữ liệu:**
   - Bật `w:tblLayout w:type="fixed"`, `w:tblW` đúng bằng bề rộng in khả dụng (`16.0 cm` hoặc `16.6 cm`).
   - Hàng tiêu đề (`r_idx == 0`) bật `w:tblHeader` để lặp lại khi bảng kéo sang trang sau.
   - Tất cả hàng bật `w:cantSplit` để tránh cắt ngang văn bản trong một ô.
   - Cột `STT` / `#` tự động căn giữa; ô dữ liệu chỉ chứa số tự động căn phải; tiêu đề cột căn giữa.
2. **Hình ảnh & Chú thích:**
   - Tự co giãn theo bề rộng vùng in nếu ảnh lớn hơn `printable_width_cm`, giữ nguyên tỷ lệ khung hình (`aspect ratio`).
   - Ảnh căn giữa, bật `keep_with_next = True` để dính liền với dòng `Hình X. ...` ngay phía dưới.
   - Chú thích bảng (`Bảng X. ...`) đặt ngay phía trên bảng và bật `keep_with_next = True`.
