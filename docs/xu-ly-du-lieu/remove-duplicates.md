# Loại trùng có kiểm soát

## Mục tiêu

Tìm và xử lý dòng trùng mà vẫn giữ nguyên bản dữ liệu nguồn.

## Dữ liệu mẫu

Bảng đăng ký có Email, Ngày đăng ký, Nguồn. Muốn mỗi email chỉ xuất hiện một lần.

## Công thức hoặc thao tác

Tạo bản sao; chọn vùng bảng → Data → Remove Duplicates → chỉ chọn cột Email nếu định nghĩa trùng là cùng email. Trước khi xóa có thể đếm dòng duy nhất bằng Excel 365: `=ROWS(UNIQUE(A2:A100))`.

## Kết quả kỳ vọng

Nếu có 100 hàng và 92 email duy nhất, công cụ sẽ giữ 92 dòng, loại 8 dòng trùng theo Email.

## Lỗi thường gặp và cách phòng tránh

Chọn đúng cột làm khóa. Nếu phải giữ bản ghi mới nhất, hãy sắp xếp ngày giảm dần trước khi Remove Duplicates.

## Bài thực hành

Ghi số hàng trước/sau; lưu bản gốc; xác nhận các cột dùng làm khóa đúng với quy tắc nghiệp vụ.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
