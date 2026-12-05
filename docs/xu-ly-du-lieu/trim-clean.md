# Làm sạch khoảng trắng và ký tự ẩn

## Mục tiêu

Chuẩn hóa dữ liệu nhập tay trước khi so khớp hoặc tổng hợp.

## Dữ liệu mẫu

A2 có nội dung dán từ email: `  Nguyen   An ` kèm ký tự xuống dòng ẩn.

## Công thức hoặc thao tác

Trong B2: `=TRIM(CLEAN(A2))`. TRIM thu gọn khoảng trắng ASCII; CLEAN loại nhiều ký tự điều khiển không in được. Với khoảng trắng không ngắt (CHAR(160)): `=TRIM(SUBSTITUTE(CLEAN(A2),CHAR(160)," "))`.

## Kết quả kỳ vọng

B2 hiển thị `Nguyen An`, giúp COUNTIF/XLOOKUP khớp ổn định hơn.

## Lỗi thường gặp và cách phòng tránh

Một số ký tự Unicode ẩn vẫn có thể còn; kiểm tra độ dài `=LEN(A2)` so với bản sạch. Giữ cột gốc để đối chiếu trước khi thay dữ liệu.

## Bài thực hành

Thử tìm chuỗi trước/sau làm sạch; xác nhận không xóa nhầm dấu hoặc ký tự có ý nghĩa.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
