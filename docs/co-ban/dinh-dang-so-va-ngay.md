# Định dạng số, tiền tệ và ngày

## Mục tiêu

Làm số liệu dễ đọc mà không biến số thành văn bản.

## Dữ liệu mẫu

Ô A2 chứa số 1250000; ô B2 chứa ngày Excel 45658; ô C2 chứa 0,075.

## Công thức hoặc thao tác

Chọn A2 → Currency/Accounting, chọn số lẻ phù hợp; B2 → Short Date; C2 → Percentage. Đổi định dạng bằng Ctrl+1.

## Kết quả kỳ vọng

A2 có thể hiển thị `1.250.000 ₫`, B2 hiển thị ngày tương ứng theo thiết lập vùng, C2 hiển thị `7,5%`; giá trị bên trong vẫn là số/ngày để tính toán.

## Lỗi thường gặp và cách phòng tránh

Không gõ dấu tiền tệ hoặc `%` vào chuỗi thay cho định dạng ô. Ngày nhìn giống ngày nhưng căn trái có thể đang là text; thử `=ISNUMBER(B2)`.

## Bài thực hành

Định dạng ba loại dữ liệu; dùng SUM trên vùng số và kiểm tra Excel tính được.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
