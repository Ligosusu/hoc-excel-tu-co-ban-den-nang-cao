# Cộng theo điều kiện với SUMIF và SUMIFS

## Mục tiêu

Tính doanh thu hoặc chi phí theo nhóm mà không lọc thủ công.

## Dữ liệu mẫu

A2:A6 là nhóm chi phí; B2:B6 là số tiền: Văn phòng 120; Đi lại 80; Văn phòng 150; Đào tạo 200; Văn phòng 30.

## Công thức hoặc thao tác

`=SUMIF(A2:A6,"Văn phòng",B2:B6)` cộng theo một điều kiện. SUMIFS nhiều điều kiện: `=SUMIFS(C2:C100,A2:A100,"Miền Bắc",B2:B100,"Hoàn tất")`.

## Kết quả kỳ vọng

SUMIF trả 300. SUMIFS trả tổng cột C cho dòng vừa Miền Bắc vừa Hoàn tất.

## Lỗi thường gặp và cách phòng tránh

SUMIF đặt vùng cộng cuối; SUMIFS đặt vùng cộng đầu. Các vùng phải có cùng chiều và kích thước.

## Bài thực hành

Đổi nhãn điều kiện và đối chiếu tổng với các dòng đã lọc.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
