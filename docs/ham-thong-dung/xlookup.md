# Tra cứu chính xác bằng XLOOKUP

## Mục tiêu

Lấy thông tin liên quan theo mã mà không đếm cột thủ công.

## Dữ liệu mẫu

A2:A5 mã SP-11, SP-12, SP-13, SP-14; B2:B5 lần lượt là Bút, Sổ, Kẹp, File; C2:C5 là đơn giá. E2 là SP-13.

## Công thức hoặc thao tác

`=XLOOKUP(E2,A2:A5,B2:B5,"Không tìm thấy")` trả tên sản phẩm. Để trả giá ở cột C, thay vùng trả về thành `C2:C5`.

## Kết quả kỳ vọng

E2 = SP-13 trả Kẹp. Nếu nhập SP-99, công thức trả “Không tìm thấy”.

## Lỗi thường gặp và cách phòng tránh

XLOOKUP không có trong một số phiên bản Excel cũ. Mã tra cứu nên duy nhất; kiểm tra khoảng trắng thừa trong mã.

## Bài thực hành

Thử mã có thật, mã thiếu, và thay vùng trả về để lấy giá.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
