# Tra cứu bằng VLOOKUP ở phiên bản cũ

## Mục tiêu

Tìm mã trong cột đầu tiên của bảng và trả về thông tin cùng hàng.

## Dữ liệu mẫu

A2:C5 có Mã SP, Tên, Đơn giá. E2 chứa SP-13; cần lấy đơn giá từ cột thứ ba.

## Công thức hoặc thao tác

`=VLOOKUP(E2,$A$2:$C$5,3,FALSE)` tìm chính xác. `FALSE` (hoặc `0`) là bắt buộc khi tra mã.

## Kết quả kỳ vọng

Nếu SP-13 nằm ở hàng 4 với đơn giá 25.000 thì công thức trả 25.000.

## Lỗi thường gặp và cách phòng tránh

VLOOKUP chỉ tìm trong cột đầu của vùng và trả về cột bên phải. Cố định bảng bằng `$`; đừng bỏ FALSE nếu cần khớp chính xác.

## Bài thực hành

Sao chép công thức xuống một số mã; cố tình bỏ mã để quan sát lỗi và xử lý bằng IFERROR nếu cần.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
