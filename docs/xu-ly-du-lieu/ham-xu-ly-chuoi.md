# Tách mã và trích xuất văn bản

## Mục tiêu

Lấy phần mã, tiền tố hoặc độ dài chuỗi theo quy tắc ổn định.

## Dữ liệu mẫu

A2 là mã đơn `HN-2026-00481`; cần lấy hai ký tự đầu, bốn ký tự năm và phần số cuối.

## Công thức hoặc thao tác

`=LEFT(A2,2)` lấy HN; `=MID(A2,4,4)` lấy 2026; `=RIGHT(A2,5)` lấy 00481; `=LEN(A2)` đếm ký tự. Excel 365 có thể dùng `=TEXTBEFORE(A2,"-")` để lấy phần trước dấu gạch đầu.

## Kết quả kỳ vọng

Các kết quả lần lượt là HN, 2026, 00481; LEN trả 13.

## Lỗi thường gặp và cách phòng tránh

RIGHT trả văn bản; giữ số 0 đầu nếu mã là định danh. TEXTBEFORE chỉ có ở phiên bản hỗ trợ.

## Bài thực hành

Tạo công thức cho từng phần mã và thử với mã có độ dài khác để xem quy tắc có còn đúng.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
