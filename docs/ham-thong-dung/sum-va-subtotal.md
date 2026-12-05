# Tính tổng bằng SUM và SUBTOTAL

## Mục tiêu

Cộng số liệu toàn bộ hoặc chỉ các hàng đang hiển thị sau khi lọc.

## Dữ liệu mẫu

B2:B6 lần lượt là 120, 80, 150, 90, 60 (nghìn đồng).

## Công thức hoặc thao tác

Tổng toàn vùng: `=SUM(B2:B6)`. Tổng bỏ qua các hàng bị lọc: `=SUBTOTAL(109,B2:B6)`. Mã 109 là SUM và bỏ cả hàng ẩn thủ công.

## Kết quả kỳ vọng

SUM trả 500. Nếu bộ lọc chỉ giữ các khoản 120, 150 và 60 thì SUBTOTAL(109,…) trả 330.

## Lỗi thường gặp và cách phòng tránh

SUBTOTAL có nhiều mã thao tác; 9 là SUM nhưng không bỏ hàng ẩn thủ công. Không cộng cả hàng tổng phụ vào vùng dữ liệu.

## Bài thực hành

Thêm bộ lọc, tính SUM và SUBTOTAL để thấy SUM không đổi còn SUBTOTAL đổi theo hàng đang thấy.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
