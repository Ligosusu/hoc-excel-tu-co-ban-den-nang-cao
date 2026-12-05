# Tạo bảng dữ liệu có cấu trúc

## Mục tiêu

Chuẩn hóa vùng dữ liệu để sắp xếp, lọc và mở rộng an toàn.

## Dữ liệu mẫu

Bảng đơn hàng có các cột Ngày, Mã đơn, Nhân viên, Khu vực, Doanh thu. Mỗi hàng là một đơn, mỗi cột là một thuộc tính; hàng đầu là tiêu đề duy nhất.

## Công thức hoặc thao tác

Chọn vùng dữ liệu, nhấn Ctrl+T, đánh dấu “My table has headers” rồi đặt tên bảng là `DonHang` trong Table Design. Công thức kiểm tra số dòng: `=ROWS(DonHang[Doanh thu])`.

## Kết quả kỳ vọng

Nếu bảng có 250 đơn, công thức trả về 250. Khi thêm một đơn ngay dưới bảng, bảng tự mở rộng và số dòng tăng lên 251.

## Lỗi thường gặp và cách phòng tránh

Không gộp ô trong vùng dữ liệu; không để tiêu đề trống/trùng; mỗi cột chỉ chứa một kiểu dữ liệu; không chèn dòng tổng vào giữa bảng.

## Bài thực hành

Thêm một đơn mới dưới bảng và xác nhận định dạng, bộ lọc cùng công thức được mở rộng.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
