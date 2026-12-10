---
name: docx-report-formatter
description: >-
  Chuẩn hóa và tạo mới báo cáo kỹ thuật, đồ án, chuyên đề hoặc báo cáo hành chính bằng Microsoft Word (.docx).
  Hỗ trợ cả hai luồng: (1) định dạng lại file .docx có sẵn (lề, font Unicode, tự nhận diện Heading, chuẩn hóa bảng biểu, co giãn ảnh, tách lỗi giãn chữ, Header/Footer động) và (2) tạo báo cáo .docx mới từ Markdown/JSON kèm trang bìa, mục lục tự động (TOC), đánh số chương/hình/bảng, callout box, code block và chữ ký.
  Sử dụng skill này khi người dùng yêu cầu định dạng báo cáo Word, chuẩn hóa file báo cáo .docx, xuất báo cáo kỹ thuật/đồ án/chuyên đề từ văn bản hoặc Markdown, hoặc chuyển đổi báo cáo .docx sang PDF để kiểm tra trình bày.
---

# Định Dạng & Tạo Báo Cáo Chuyên Nghiệp (.docx)

Skill này cung cấp quy trình và bộ script Python chuẩn hóa để **tạo mới** hoặc **định dạng lại** tài liệu báo cáo Microsoft Word (`.docx`) cho đồ án, báo cáo kỹ thuật, chuyên đề, và văn bản hành chính Việt Nam — kèm kiểm tra cấu trúc và xuất PDF xác minh trang.

---

## 1. Chọn Luồng Xử Lý Phù Hợp

| Nhu cầu của người dùng | Script sử dụng | Đầu vào |
| :--- | :--- | :--- |
| **Có sẵn file `.docx` lộn xộn cần chuẩn hóa** | [reformat_report.py](./scripts/reformat_report.py) | File `.docx` gốc |
| **Tạo báo cáo `.docx` mới từ nội dung/Markdown/JSON** | [build_report.py](./scripts/build_report.py) | File `.md` (kèm frontmatter) hoặc `.json` |
| **Kiểm tra lỗi hiển thị, cập nhật TOC & xuất PDF** | [export_and_verify.py](./scripts/export_and_verify.py) | File `.docx` đã tạo/chuẩn hóa |

> [!NOTE]
> Thư viện lõi và preset nằm tại [report_presets.py](./scripts/report_presets.py) và [docx_helpers.py](./scripts/docx_helpers.py).
> Chỉ phụ thuộc `python-docx` và `lxml` (tùy chọn `Pillow` để giữ tỷ lệ ảnh gốc và `pypdf` để kiểm tra trang PDF).

---

## 2. Chọn Preset Định Dạng

Xem bảng thông số đầy đủ tại [vietnam-report-standards.md](./references/vietnam-report-standards.md).

| Preset | Đối tượng phù hợp | Khổ & Lề (T-B-L-R) | Font & Cỡ chữ | Bề rộng bảng |
| :--- | :--- | :--- | :--- | :--- |
| `vn-standard` *(mặc định)* | Báo cáo kỹ thuật, đồ án, chuyên đề tại Việt Nam | A4 (`2.0 - 2.0 - 3.0 - 2.0 cm`) | `Times New Roman`, `13 pt`, Navy `#002060` | `16.0 cm` |
| `modern` | Báo cáo kỹ thuật quốc tế, doanh nghiệp, kinh doanh | A4 (`2.2 - 2.2 - 2.2 - 2.2 cm`) | `Calibri`, `11 pt`, Classic Blue `#0F4C81` | `16.6 cm` |
| `vn-admin` | Báo cáo hành chính chuẩn Nghị định 30/2020/NĐ-CP | A4 (`2.0 - 2.0 - 3.0 - 2.0 cm`) | `Times New Roman`, `13.5 pt`, Quốc hiệu & Tiêu ngữ | `16.0 cm` |

---

## 3. Quy Trình Thực Thi Chuẩn

### Bước 1: Xác định trình thông dịch Python
Trên Windows, lệnh `python` đôi khi trỏ vào Microsoft Store alias. Kiểm tra nhanh bằng `py -3 --version` (hoặc Python trong `.venv` của dự án nếu có).

### Bước 2A: Trường hợp chuẩn hóa file `.docx` có sẵn
1. **Không ghi đè file gốc khi chưa được yêu cầu** (mặc định xuất ra `<ten_file>_formatted.docx`).
2. Chạy [reformat_report.py](./scripts/reformat_report.py) từ thư mục gốc của skill:
   ```powershell
   py "scripts/reformat_report.py" "bao_cao_goc.docx" -o "bao_cao_chuan.docx" --preset vn-standard
   ```
3. Các tùy chọn hữu ích:
   - `--header-left "Tên báo cáo"` / `--header-right "Mã tài liệu"` / `--footer-left "Đơn vị"`
   - `--skip-first-page-hf auto|always|never` (mặc định `auto` giữ sạch trang bìa)
   - `--no-detect-headings` nếu tài liệu đã có Heading chuẩn và không muốn tự suy luận thêm từ chữ đậm.

### Bước 2B: Trường hợp tạo báo cáo mới từ Markdown hoặc JSON
1. Soạn hoặc chuẩn hóa nội dung nguồn theo cú pháp tại [markdown-report-syntax.md](./references/markdown-report-syntax.md) (có thể sao chép khung mẫu từ [report_frontmatter_template.md](./resources/report_frontmatter_template.md) hoặc [report_json_template.json](./resources/report_json_template.json), và xem ví dụ hoàn chỉnh tại [sample_technical_report.md](./examples/sample_technical_report.md) và [sample_report_config.json](./examples/sample_report_config.json)).
2. Chạy [build_report.py](./scripts/build_report.py) từ thư mục gốc của skill:
   ```powershell
   py "scripts/build_report.py" "report.md" -o "output/report.docx" --preset vn-standard
   ```
3. Các cờ tùy chọn nhanh: `--no-cover`, `--no-toc`, `--no-auto-number`.

### Bước 3: Kiểm tra cấu trúc, cập nhật Mục lục (TOC) & Xuất PDF xác minh
Luôn chạy bước kiểm tra sau khi tạo hoặc chuẩn hóa xong:
```powershell
py "scripts/export_and_verify.py" "output/report.docx"
```
Script này thực hiện 3 việc:
1. Kiểm tra kỹ thuật `.docx`: bề rộng bảng không tràn vùng in, ảnh không tràn lề, không có `\n` hay `<w:br/>` bên trong đoạn văn căn đều (`JUSTIFY`), thống kê Heading & Table.
2. Trên Windows có Microsoft Word: mở nền qua Word COM, cập nhật toàn bộ `TablesOfContents` và `Fields` (để **số trang Mục lục và `Trang X / Y` chính xác 100%** ngay trong file `.docx`), lưu lại `.docx` và xuất PDF vector sắc nét (fallback sang LibreOffice nếu chạy trên Linux/macOS).
3. Đọc lại PDF bằng `pypdf` (nếu có) để kiểm tra tổng số trang, phát hiện trang trắng bất thường và in tóm tắt từng trang.

---

## 4. Các Bất Biến Kỹ Thuật Bắt Buộc (Invariants)

Khi tự chỉnh sửa hoặc mở rộng code định dạng Word, phải tuân thủ các nguyên tắc sau:
1. **Justification Invariant**: Tuyệt đối không đặt `\n` hoặc `<w:br/>` bên trong một đoạn văn có `WD_ALIGN_PARAGRAPH.JUSTIFY` (Word sẽ kéo dãn dòng trước ngắt dòng rộng hết trang). Mỗi gạch đầu dòng, mục số hoặc dòng ngắt đoạn phải là một `paragraph` riêng.
2. **Unicode 4 vùng `<w:rFonts>`**: Luôn gán đủ `w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia` để tiếng Việt có dấu không bị nhảy font khi mở trên máy khác.
3. **Bảng biểu cố định & chống vỡ trang**: Phải set đủ `tblW`, `tblLayout="fixed"`, `tblGrid` và `tcW` (theo dxa) tính cả ô gộp ngang (`gridSpan`); luôn bật `w:tblHeader` cho hàng tiêu đề và `w:cantSplit` cho các hàng dữ liệu. Giữ nguyên bảng dàn trang không viền (Quốc hiệu, Chữ ký).
4. **Không mồ côi tiêu đề / chú thích**: Mọi Heading (`H1`–`H3`), ảnh có chú thích dưới và tiêu đề bảng (`Bảng X.`) phía trên bảng đều phải bật `keep_with_next = True`.
5. **Thao tác XML sạch**: Luôn xóa thẻ XML cũ (`w:shd`, `w:tcMar`, `w:tblBorders`, `w:pgBorders`) và chèn lại đúng thứ tự schema OOXML, tuyệt đối không `.append()` trùng lặp.
