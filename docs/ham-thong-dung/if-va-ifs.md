# Phân loại bằng IF và IFS

## Mục tiêu

Chuyển điều kiện nghiệp vụ thành nhãn nhất quán.

## Dữ liệu mẫu

C2 là điểm SLA theo phần trăm: 97%. Quy tắc: từ 95% là Tốt, từ 85% là Đạt, còn lại là Cần cải thiện.

## Công thức hoặc thao tác

Công thức lồng: `=IF(C2>=95%,"Tốt",IF(C2>=85%,"Đạt","Cần cải thiện"))`. Excel hỗ trợ IFS: `=IFS(C2>=95%,"Tốt",C2>=85%,"Đạt",TRUE,"Cần cải thiện")`.

## Kết quả kỳ vọng

Với 97%, kết quả là Tốt; 90% là Đạt; 80% là Cần cải thiện.

## Lỗi thường gặp và cách phòng tránh

Kiểm tra điều kiện theo thứ tự từ ngưỡng cao xuống thấp. Nếu bỏ nhánh cuối, giá trị không khớp có thể trả lỗi #N/A với IFS.

## Bài thực hành

Thử lần lượt 97%, 90%, 80%, 100% và 0%; xác nhận đúng chính sách.

### Checklist

- [ ] Làm việc trên bản sao hoặc dữ liệu thử khi thao tác có thể ghi đè.
- [ ] Kiểm tra kiểu dữ liệu và vùng tham chiếu trước khi sao chép công thức.
- [ ] Đối chiếu kết quả với một phép tính hoặc mẫu kiểm tra độc lập.
