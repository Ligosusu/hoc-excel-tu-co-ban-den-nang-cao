# Tạo PivotTable tổng doanh thu theo khu vực

## Mục tiêu

Tổng hợp dữ liệu lớn linh hoạt bằng cách kéo trường vào hàng, cột và giá trị.

## Dữ liệu mẫu

Bảng DonHang có cột Khu vực, Nhân viên, Tháng, Doanh thu. Mục tiêu: tổng doanh thu mỗi khu vực.

## Công thức hoặc thao tác

Chọn ô trong bảng → Insert → PivotTable → New Worksheet. Kéo Khu vực vào Rows; Doanh thu vào Values; mở Value Field Settings và chọn Sum (không phải Count).

## Kết quả kỳ vọng

PivotTable có một dòng mỗi khu vực và tổng doanh thu tương ứng. Nếu doanh thu 120, 80 và 50 triệu ở Miền Bắc thì tổng là 250 triệu.

## Lỗi thường gặp và cách phòng tránh

Nếu Excel hiện Count of Doanh thu, dữ liệu có thể chứa text hoặc vùng không đúng kiểu số. Refresh sau khi thay nguồn; với Table, nguồn tự mở rộng.

## Bài thực hành

Đối chiếu tổng PivotTable với `=SUM(DonHang[Doanh thu])` trước và sau bộ lọc.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
