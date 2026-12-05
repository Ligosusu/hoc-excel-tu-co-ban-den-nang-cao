# Tham chiếu tương đối và tuyệt đối

## Mục tiêu

Sao chép công thức đúng khi một tham số cần cố định.

## Dữ liệu mẫu

A2 là giá chưa thuế 1.000.000; B1 là thuế suất 8%. Cần tính thuế ở C2 rồi sao chép xuống.

## Công thức hoặc thao tác

Tại C2 nhập `=A2*$B$1`. A2 là tham chiếu tương đối; `$B$1` cố định cả cột và hàng. Nhấn F4 khi con trỏ ở địa chỉ để chuyển kiểu tham chiếu.

## Kết quả kỳ vọng

C2 trả 80.000. Nếu A3 là 500.000, công thức sau khi kéo xuống trở thành `=A3*$B$1` và trả 40.000.

## Lỗi thường gặp và cách phòng tránh

Nếu sao chép công thức mà thuế suất đổi sang B2, hãy kiểm tra dấu `$`. `$B1` chỉ cố định cột; `B$1` chỉ cố định hàng.

## Bài thực hành

Thử kéo công thức xuống ba dòng; chọn từng ô để quan sát địa chỉ tham chiếu.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
