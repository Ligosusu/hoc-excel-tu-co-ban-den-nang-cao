# Nhóm ngày và dùng Slicer trong PivotTable

## Mục tiêu

Đọc xu hướng theo tháng/quý và cho người xem lọc báo cáo trực quan.

## Dữ liệu mẫu

Cột Ngày chứa ngày Excel thực, Doanh thu có kiểu số. Muốn xem doanh thu theo tháng và lọc Khu vực nhanh.

## Công thức hoặc thao tác

Đưa Ngày vào Rows và Doanh thu vào Values; nhấp phải một ngày → Group → Months và Years. Chọn PivotTable Analyze → Insert Slicer → Khu vực.

## Kết quả kỳ vọng

PivotTable hiển thị tổng theo năm/tháng; bấm Miền Nam trên Slicer để lọc báo cáo.

## Lỗi thường gặp và cách phòng tránh

Nếu Group bị vô hiệu, kiểm tra ô ngày trống, text hoặc giá trị lỗi. Đặt định dạng ngày thật cho cột trước khi tạo PivotTable.

## Bài thực hành

Thử chọn riêng một năm và một khu vực; xóa bộ lọc và đối chiếu tổng toàn kỳ.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
