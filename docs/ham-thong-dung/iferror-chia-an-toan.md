# Xử lý lỗi và chia an toàn

## Mục tiêu

Tránh hiển thị lỗi không thân thiện nhưng vẫn giữ khả năng phát hiện dữ liệu sai.

## Dữ liệu mẫu

B2 là số lỗi (3), C2 là tổng yêu cầu (0). Cần tính tỷ lệ lỗi; hàng có tổng bằng 0 chưa thể tính tỷ lệ.

## Công thức hoặc thao tác

`=IFERROR(B2/C2,0)` trả 0 khi có lỗi. Nếu cần phân biệt “không có mẫu”, dùng `=IF(C2=0,"Chưa có dữ liệu",B2/C2)`.

## Kết quả kỳ vọng

Với C2=0, công thức thứ nhất trả 0; công thức thứ hai trả “Chưa có dữ liệu”. Với B2=3, C2=60, kết quả là 5%.

## Lỗi thường gặp và cách phòng tránh

Không che mọi lỗi bằng 0 nếu 0 có nghĩa nghiệp vụ khác với thiếu dữ liệu. Tỷ lệ nên định dạng phần trăm.

## Bài thực hành

Thử mẫu số 0 và 60; quyết định hiển thị 0, trống hay trạng thái chưa có dữ liệu.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
