# Tạo danh sách chọn bằng Data Validation

## Mục tiêu

Giảm lỗi nhập trạng thái hoặc bộ phận bằng danh sách giá trị hợp lệ.

## Dữ liệu mẫu

Cột C có trạng thái đơn; chỉ chấp nhận Mới, Đang xử lý, Hoàn tất, Hủy.

## Công thức hoặc thao tác

Đặt các trạng thái ở `Lists!A2:A5`; chọn cột C trong bảng → Data → Data Validation → Allow: List → Source `=Lists!$A$2:$A$5`. Bật In-cell dropdown và Error Alert kiểu Stop.

## Kết quả kỳ vọng

Người nhập có thể chọn một trong bốn trạng thái; giá trị khác bị cảnh báo.

## Lỗi thường gặp và cách phòng tránh

Không gõ danh sách phân tách bằng dấu phẩy nếu môi trường vùng dùng dấu phân cách khác; tham chiếu vùng danh sách sẽ dễ bảo trì hơn.

## Bài thực hành

Thử chọn giá trị hợp lệ và nhập tay một từ không hợp lệ; kiểm tra thông báo.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
