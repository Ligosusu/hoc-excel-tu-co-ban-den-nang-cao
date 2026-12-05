# Tính trung bình, thấp nhất và cao nhất

## Mục tiêu

Tóm tắt nhanh mức độ và khoảng biến động của một chỉ tiêu.

## Dữ liệu mẫu

B2:B6 có số đơn hoàn tất mỗi ngày: 12, 15, 9, 20, 14.

## Công thức hoặc thao tác

Dùng `=AVERAGE(B2:B6)`, `=MIN(B2:B6)`, `=MAX(B2:B6)`. Có thể đếm số ngày có dữ liệu bằng `=COUNT(B2:B6)`.

## Kết quả kỳ vọng

Kết quả trung bình 14; thấp nhất 9; cao nhất 20; COUNT trả 5.

## Lỗi thường gặp và cách phòng tránh

AVERAGE bỏ qua ô trống nhưng tính số 0; xác định ô trống có ý nghĩa gì. MAX/MIN sẽ bỏ qua văn bản trong vùng.

## Bài thực hành

Tính bốn chỉ số rồi diễn giải trung bình so với ngày thấp/cao nhất.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
