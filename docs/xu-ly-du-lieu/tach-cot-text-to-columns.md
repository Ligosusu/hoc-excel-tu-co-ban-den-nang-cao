# Tách một cột bằng Text to Columns

## Mục tiêu

Chia họ tên hoặc mã ghép thành các cột riêng khi dấu phân cách nhất quán.

## Dữ liệu mẫu

A2:A4 lần lượt `Lan,Phạm`, `Minh,Lê`, `An,Trần` (Tên gọi, Họ; phân tách bằng dấu phẩy).

## Công thức hoặc thao tác

Sao lưu cột gốc; chọn A2:A4 → Data → Text to Columns → Delimited → chọn Comma → Finish. Công thức Excel 365 thay thế: `=TEXTSPLIT(A2,",")`.

## Kết quả kỳ vọng

A thành hai cột: tên gọi và họ; không ghi đè dữ liệu bên phải.

## Lỗi thường gặp và cách phòng tránh

Nếu dữ liệu có dấu phẩy trong dấu ngoặc kép hoặc số dấu phân cách không đều, kiểm tra bản xem trước. Đảm bảo cột đích trống.

## Bài thực hành

Thực hành trên bản sao; xác nhận số dòng không đổi và trường được tách đúng.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
