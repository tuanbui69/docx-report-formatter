# Cú Pháp Đầu Vào Markdown & JSON Cho `build_report.py`

## 1. Cấu Trúc File Markdown + Frontmatter

Đặt khối metadata ở đầu file `.md` giữa hai dòng `---`:

```markdown
---
title: "BÁO CÁO NGHIÊN CỨU HỆ THỐNG GIÁM SÁT NĂNG LƯỢNG"
subtitle: "Kiến trúc thu thập dữ liệu thời gian thực và phân tích phụ tải"
report_type: "BÁO CÁO CHUYÊN ĐỀ KỸ THUẬT"
organization: "TRUNG TÂM CÔNG NGHỆ & GIẢI PHÁP SỐ"
department: "PHÒNG KỸ THUẬT HỆ THỐNG"
course: "Dự án Năng lượng thông minh 2026"
report_code: "BC-KT-2026-01"
author: "Nguyễn Văn A"
instructor: "TS. Trần Văn B"
reviewer: "Lê Thị C"
version: "v1.0"
location: "Hà Nội"
date: "Tháng 12 năm 2026"
preset: "vn-standard"
cover: true
toc: true
auto_number: true
header_left: "Báo cáo Hệ thống Giám sát Năng lượng"
header_right: "BC-KT-2026-01"
footer_left: "Phòng Kỹ thuật Hệ thống"
signature_left_title: "Người lập báo cáo"
signature_left_name: "Nguyễn Văn A"
signature_right_title: "Phê duyệt"
signature_right_name: "Lê Thị C"
---
```

### Ý nghĩa các cờ điều khiển
- `preset`: `vn-standard` | `modern` | `vn-admin`
- `cover`: `true` / `false` (tạo trang bìa riêng cho `vn-standard`/`modern`, hoặc khối Quốc hiệu cho `vn-admin`)
- `toc`: `true` / `false` (chèn trang Mục lục tự động `TOC \o "1-3"`)
- `auto_number`: `true` / `false` (tự động đánh số `1.`, `1.1.`, `1.1.1.` cho `#`, `##`, `###`; tự bỏ qua nếu tiêu đề đã ghi sẵn số hoặc `Chương X`)

---

## 2. Các Thành Phần Nội Dung Hỗ Trợ Trong Markdown

### Tiêu đề & Đánh số thông minh
- `# Chương mục chính` -> Heading 1 (tự động `1. CHƯƠNG MỤC CHÍNH` với `vn-standard`)
- `## Mục cấp hai` -> Heading 2 (`1.1. Mục cấp hai`)
- `### Mục cấp ba` -> Heading 3 (`1.1.1. Mục cấp ba`)
- `#### Tiểu mục` -> Tiêu đề in đậm, không đưa vào TOC 3 cấp

### Định dạng nội dòng (Inline)
- `**in đậm**`, `*in nghiêng*`, `***đậm nghiêng***`, `` `mã lệnh` ``, `[nhãn](https://...)`

### Danh sách
- Bullet (`- `, `* `, `+ `) và Số (`1. `, `2. `), hỗ trợ thụt lề lồng cấp (2 hoặc 4 khoảng trắng). Mỗi mục trở thành một đoạn riêng biệt chuẩn Word (không dùng `\n`).

### Bảng kèm chú thích
Đặt dòng `Bảng: ...` ngay phía trên bảng Markdown:
```markdown
Bảng: Thông số cấu hình hệ thống

| Thành phần | Thông số | Đơn vị | Ghi chú |
| :--- | :---: | :---: | :--- |
| CPU | 8 vCPU | Core | Chạy liên tục |
| RAM | 32 | GB | ECC DDR5 |
```

### Hình ảnh kèm chú thích
```markdown
![Sơ đồ kiến trúc tổng thể hệ thống](images/architecture.png)
```
Nếu có mô tả trong `[...]`, script tự đánh số `Hình 1.`, `Hình 2.` và tự co giãn ảnh vừa vùng in.

### Hộp thông báo (Callout Boxes)
```markdown
> [!NOTE] Tiêu đề ghi chú
> Nội dung ghi chú ngắn gọn.

> [!WARNING] Cảnh báo vận hành
> Cần kiểm tra tải trước khi chuyển mạch.

> [!TIP] Khuyến nghị tối ưu
> Nên cấu hình bộ đệm vòng để giảm I/O.
```
Các loại được hỗ trợ: `NOTE`, `IMPORTANT`, `TIP`, `WARNING`, `CAUTION`.

### Khối mã nguồn & Ngắt trang thủ công
- Khối mã nguồn: ```` ```python ... ``` ````
- Ngắt trang chủ động: `<!-- pagebreak -->` hoặc `\pagebreak`

---

## 3. Cấu Trúc File JSON Đầu Vào

```json
{
  "preset": "modern",
  "meta": {
    "title": "System Architecture Review",
    "subtitle": "Q4 Performance & Reliability Report",
    "organization": "Engineering Division",
    "author": "Tech Lead",
    "report_code": "ENG-2026-04",
    "date": "2026-12-11",
    "cover": true,
    "toc": true,
    "auto_number": true
  },
  "sections": [
    {
      "title": "Executive Summary",
      "level": 1,
      "blocks": [
        { "type": "paragraph", "text": "Nội dung **tóm tắt** điều hành." },
        { "type": "callout", "kind": "TIP", "title": "Key Takeaway", "lines": ["Latency giảm 38%."] },
        {
          "type": "table",
          "caption": "Chỉ số hiệu năng chính",
          "headers": ["Metric", "Before", "After"],
          "rows": [["P95 Latency", "420 ms", "260 ms"]]
        }
      ]
    }
  ]
}
```
