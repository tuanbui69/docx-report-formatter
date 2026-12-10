---
title: "BÁO CÁO KỸ THUẬT HỆ THỐNG GIÁM SÁT VÀ TỰ ĐỘNG HÓA TRẠM BƠM THÔNG MINH"
subtitle: "Thiết kế kiến trúc điều khiển PLC, thu thập dữ liệu SCADA và tối ưu hóa vận hành năng lượng"
report_type: "BÁO CÁO CHUYÊN ĐỀ KỸ THUẬT"
organization: "VIỆN KỸ THUẬT TỰ ĐỘNG HÓA & ĐIỀU KHIỂN"
department: "BỘ MÔN HỆ THỐNG ĐIỀU KHIỂN CÔNG NGHIỆP"
course: "Đồ án Chuyên ngành Tự động hóa"
report_code: "BC-TDH-2026-01"
author: "Nguyễn Minh Khoa"
instructor: "TS. Trần Quốc Bảo"
reviewer: "PGS.TS. Lê Văn Hùng"
version: "v1.0"
location: "Hà Nội"
date: "Tháng 12 năm 2026"
preset: "vn-standard"
cover: true
toc: true
auto_number: true
header_left: "Báo cáo Kỹ thuật Trạm bơm thông minh"
header_right: "BC-TDH-2026-01"
footer_left: "Bộ môn Hệ thống Điều khiển Công nghiệp"
signature_left_title: "Người thực hiện"
signature_left_name: "Nguyễn Minh Khoa"
signature_right_title: "Giảng viên hướng dẫn"
signature_right_name: "TS. Trần Quốc Bảo"
---

# Tổng quan hệ thống và mục tiêu thiết kế

## Bối cảnh bài toán vận hành

Trong các hệ thống cấp thoát nước công nghiệp và đô thị hiện nay, việc vận hành trạm bơm theo lịch cố định thường gây tiêu hao điện năng lớn vào giờ thấp điểm và khó phản ứng kịp khi lưu lượng biến động đột ngột. Giải pháp điều khiển vòng kín kết hợp biến tần và giám sát SCADA cho phép duy trì áp suất đường ống ổn định, kéo dài tuổi thọ thiết bị cơ khí và giảm chi phí bảo trì.

> [!NOTE] Phạm vi áp dụng của báo cáo
> Tài liệu này trình bày thiết kế kiến trúc phần cứng, phân bổ tín hiệu vào/ra (I/O), thuật toán điều khiển luân phiên bơm và kết quả đánh giá hiệu năng sau 30 ngày chạy thử nghiệm mô hình.

## Mục tiêu kỹ thuật trọng tâm

Hệ thống được xây dựng nhằm đáp ứng đồng thời các yêu cầu kỹ thuật cốt lõi sau:

- Duy trì áp suất đầu ra ổn định tại giá trị đặt `4.5 bar` với sai số xác lập nhỏ hơn `±0.15 bar`.
- Tự động luân phiên thứ tự khởi động giữa 3 cụm bơm để cân bằng số giờ vận hành tích lũy.
- Tích hợp cơ chế bảo vệ chống chạy khô, quá dòng biến tần và chuyển chế độ *Local/Remote* không gián đoạn.
- Lưu trữ lịch sử cảnh báo và nhật ký vận hành phục vụ truy xuất báo cáo định kỳ.

# Kiến trúc phần cứng và phân bổ tín hiệu

## Cấu trúc tầng điều khiển

Kiến trúc hệ thống được phân thành 3 tầng rõ rệt: tầng trường (cảm biến áp suất `4–20 mA`, phao mức, biến tần), tầng điều khiển trung tâm (PLC công nghiệp) và tầng giám sát HMI/SCADA truyền thông qua chuẩn `Modbus TCP/IP`.

Bảng: Danh mục thiết bị chính và thông số kỹ thuật tại tủ điều khiển

| STT | Tên thiết bị | Mã hiệu / Chuẩn | Số lượng | Ghi chú lắp đặt |
| :---: | :--- | :--- | :---: | :--- |
| 1 | Bộ điều khiển trung tâm PLC | S7-1200 CPU 1214C | 1 | Tích hợp 14 DI / 10 DO / 2 AI |
| 2 | Biến tần điều khiển động cơ | SINAMICS V20 7.5 kW | 3 | Hỗ trợ truyền thông USS / Modbus |
| 3 | Cảm biến áp suất đường ống | 0–10 bar, ngõ ra 4–20 mA | 2 | Lắp dự phòng nóng tại ống góp |
| 4 | Màn hình vận hành tại tủ | HMI KTP700 Basic 7 inch | 1 | Cấp bảo vệ mặt trước IP65 |

## Thuật toán điều khiển luân phiên và gọi bơm tăng cường

Khi áp suất thực tế giảm thấp hơn ngưỡng đặt trong khoảng thời gian trễ `T_delay`, bộ điều khiển PID điều chỉnh tăng tần số bơm chính. Nếu bơm chính đã đạt `50 Hz` mà áp suất vẫn chưa đạt sau `15 giây`, hệ thống gọi thêm bơm phụ theo nguyên tắc ưu tiên bơm có **tổng thời gian chạy nhỏ nhất**.

```python
def select_next_pump(pumps: list[dict]) -> str | None:
    """Chọn bơm sẵn sàng có tổng giờ chạy thấp nhất để cân bằng tải."""
    available = [p for p in pumps if p["ready"] and not p["running"] and not p["fault"]]
    if not available:
        return None
    chosen = min(available, key=lambda item: item["runtime_hours"])
    return chosen["id"]
```

> [!WARNING] Lưu ý an toàn khi bảo trì
> Trước khi chuyển công tắc sang chế độ bảo dưỡng (`MAN/MAINT`), kỹ thuật viên phải xác nhận van chặn cửa đẩy đã đóng hoàn toàn và khóa liên động phần mềm đã được kích hoạt.

# Kết quả kiểm thử và đánh giá hiệu năng

## So sánh hiệu quả vận hành trước và sau cải tiến

Quá trình đo kiểm được thực hiện liên tục trong 30 ngày với cùng biểu đồ phụ tải tham chiếu để đối chiếu mức tiêu thụ điện năng và độ ổn định áp suất.

Bảng: Kết quả so sánh chỉ số vận hành giữa chế độ cũ và hệ thống mới

| Chỉ tiêu đánh giá | Chế độ khởi động sao-tam giác | Hệ thống PLC + Biến tần | Mức cải thiện |
| :--- | :---: | :---: | :---: |
| Điện năng tiêu thụ trung bình (kWh/ngày) | 412.5 | 318.0 | -22.9% |
| Độ dao động áp suất cực đại (bar) | 0.85 | 0.12 | -85.9% |
| Độ lệch giờ chạy giữa 3 bơm (giờ/tháng) | 94.0 | 6.5 | -93.1% |

> [!TIP] Khuyến nghị mở rộng giai đoạn tiếp theo
> Có thể bổ sung đồng hồ đo lưu lượng điện từ tích hợp ngõ ra xung hoặc `RS-485` để tính toán chỉ số suất tiêu hao năng lượng riêng (`kWh/m³`) trực tiếp trên giao diện SCADA.

# Kết luận và kiến nghị

Hệ thống điều khiển trạm bơm thông minh sau khi chuẩn hóa phần cứng và thuật toán luân phiên đã đạt toàn bộ chỉ tiêu kỹ thuật đề ra, vận hành ổn định, giảm đáng kể dòng khởi động và tiết kiệm hơn 22% chi phí điện năng. Đề xuất tiếp tục theo dõi dữ liệu rung động động cơ trong quý tiếp theo để xây dựng ngưỡng cảnh báo bảo trì dự đoán.
