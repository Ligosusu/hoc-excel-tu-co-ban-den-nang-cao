# Đếm theo một hoặc nhiều điều kiện

## Mục tiêu

Đếm đơn, ticket hoặc nhân viên theo trạng thái và tiêu chí khác.

## Dữ liệu mẫu

A2:A7 là Trạng thái; B2:B7 là Khu vực. Đếm đơn “Hoàn tất” ở “Miền Bắc”.

## Công thức hoặc thao tác

Một điều kiện: `=COUNTIF(A2:A7,"Hoàn tất")`. Hai điều kiện: `=COUNTIFS(A2:A7,"Hoàn tất",B2:B7,"Miền Bắc")`. Đếm trạng thái bắt đầu bằng “Đang”: `=COUNTIF(A2:A7,"Đang*")`.

## Kết quả kỳ vọng

Với 4 dòng Hoàn tất, trong đó 2 dòng Miền Bắc, COUNTIF trả 4 và COUNTIFS trả 2.

## Lỗi thường gặp và cách phòng tránh

Các vùng trong COUNTIFS phải cùng kích thước. Dùng dấu nháy cho điều kiện chữ; ký tự `*` đại diện chuỗi bất kỳ.

## Bài thực hành

Tạo một bảng nhỏ, đếm theo trạng thái và theo trạng thái kết hợp khu vực.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
