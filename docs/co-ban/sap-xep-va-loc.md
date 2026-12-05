# Sắp xếp và lọc dữ liệu an toàn

## Mục tiêu

Tìm nhanh tập con dữ liệu mà không làm lệch hàng.

## Dữ liệu mẫu

Bảng nhân viên có Mã, Tên, Phòng ban, Ngày vào làm. Muốn xem nhân viên phòng Kế toán, ngày vào làm mới nhất trước.

## Công thức hoặc thao tác

Bấm một ô trong bảng `NhanVien`, lọc Phòng ban = Kế toán, sau đó sắp xếp Ngày vào làm từ mới đến cũ. Nếu cần kết quả động ở vùng khác (Excel 365): `=SORT(FILTER(NhanVien,NhanVien[Phòng ban]="Kế toán"),4,-1)`.

## Kết quả kỳ vọng

Bảng lọc chỉ hiện các hàng Kế toán; công thức động trả các hàng phù hợp đã sắp xếp theo cột thứ tư giảm dần.

## Lỗi thường gặp và cách phòng tránh

Không chọn riêng một cột rồi sắp xếp nếu các cột còn lại phải đi cùng hàng. Kiểm tra bộ lọc đang áp dụng trước khi copy hoặc tính tổng.

## Bài thực hành

Thử lọc một phòng ban, xóa bộ lọc, rồi sắp xếp toàn bảng và xác minh Mã vẫn đi cùng Tên.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
