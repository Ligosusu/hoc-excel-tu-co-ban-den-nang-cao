# Học Excel từ cơ bản đến nâng cao

Tài liệu thực hành Excel cho công việc văn phòng, đi từ tổ chức dữ liệu đến hàm, làm sạch dữ liệu, PivotTable và biểu đồ. Mỗi bài có tình huống, dữ liệu mẫu, công thức hoặc thao tác cụ thể, kết quả mong đợi và lỗi cần tránh.

> Công thức minh họa dùng tên hàm tiếng Anh và dấu phẩy. Tùy ngôn ngữ, thiết lập vùng và phiên bản Excel, máy bạn có thể cần tên hàm bản địa hoặc dấu chấm phẩy làm dấu phân cách đối số.

## Mục lục
- [Nền tảng](docs/co-ban/)
  - [Tạo bảng dữ liệu có cấu trúc](docs/co-ban/tao-bang-chuan.md)
  - [Tham chiếu tương đối và tuyệt đối](docs/co-ban/tham-chieu-tuong-doi-tuyet-doi.md)
  - [Định dạng số, tiền tệ và ngày](docs/co-ban/dinh-dang-so-va-ngay.md)
  - [Sắp xếp và lọc dữ liệu an toàn](docs/co-ban/sap-xep-va-loc.md)
- [Hàm thông dụng](docs/ham-thong-dung/)
  - [Tính tổng bằng SUM và SUBTOTAL](docs/ham-thong-dung/sum-va-subtotal.md)
  - [Tính trung bình, thấp nhất và cao nhất](docs/ham-thong-dung/average-min-max.md)
  - [Phân loại bằng IF và IFS](docs/ham-thong-dung/if-va-ifs.md)
  - [Đếm theo một hoặc nhiều điều kiện](docs/ham-thong-dung/countif-countifs.md)
  - [Cộng theo điều kiện với SUMIF và SUMIFS](docs/ham-thong-dung/sumif-sumifs.md)
  - [Tra cứu chính xác bằng XLOOKUP](docs/ham-thong-dung/xlookup.md)
  - [Tra cứu bằng VLOOKUP ở phiên bản cũ](docs/ham-thong-dung/vlookup.md)
  - [Xử lý lỗi và chia an toàn](docs/ham-thong-dung/iferror-chia-an-toan.md)
- [Xử lý dữ liệu](docs/xu-ly-du-lieu/)
  - [Làm sạch khoảng trắng và ký tự ẩn](docs/xu-ly-du-lieu/trim-clean.md)
  - [Tách mã và trích xuất văn bản](docs/xu-ly-du-lieu/ham-xu-ly-chuoi.md)
  - [Tách một cột bằng Text to Columns](docs/xu-ly-du-lieu/tach-cot-text-to-columns.md)
  - [Loại trùng có kiểm soát](docs/xu-ly-du-lieu/remove-duplicates.md)
  - [Tạo danh sách chọn bằng Data Validation](docs/xu-ly-du-lieu/data-validation.md)
- [Phân tích và trực quan hóa](docs/phan-tich-va-bieu-do/)
  - [Tạo PivotTable tổng doanh thu theo khu vực](docs/phan-tich-va-bieu-do/pivottable-co-ban.md)
  - [Phân tích chéo tháng và khu vực](docs/phan-tich-va-bieu-do/pivottable-nhieu-chieu.md)
  - [Nhóm ngày và dùng Slicer trong PivotTable](docs/phan-tich-va-bieu-do/group-date-slicer.md)
  - [Chọn biểu đồ cột hoặc đường](docs/phan-tich-va-bieu-do/bieu-do-cot-va-duong.md)
  - [Làm rõ biểu đồ bằng nhãn và màu có chủ đích](docs/phan-tich-va-bieu-do/bieu-do-kiem-soat-chat-luong.md)

## Cấu trúc thư mục

```text
.
├── README.md
└── docs
    ├── co-ban/                 # Bảng, tham chiếu, định dạng, lọc
    ├── ham-thong-dung/         # Tổng hợp, điều kiện, tra cứu, xử lý lỗi
    ├── xu-ly-du-lieu/          # Làm sạch, tách, kiểm tra dữ liệu
    └── phan-tich-va-bieu-do/  # PivotTable và biểu đồ
```

## Lộ trình học đề xuất

1. Hoàn thành nhóm Nền tảng và kiểm tra kiểu dữ liệu.
2. Luyện hàm trên bản sao dữ liệu nhỏ trước khi áp dụng vào tệp thật.
3. Làm sạch và xác nhận dữ liệu trước khi tổng hợp.
4. Dùng PivotTable để khám phá, sau đó chọn biểu đồ trả lời một câu hỏi cụ thể.
5. Lưu bản gốc, ghi lại giả định và kiểm tra tổng đối chiếu.

## Phiên bản và an toàn dữ liệu

XLOOKUP, FILTER, SORT, TEXTSPLIT, UNIQUE và TEXTBEFORE cần phiên bản Excel hỗ trợ mảng động. Tệp quan trọng nên lưu bản sao trước khi xóa trùng, chuyển đổi hoặc ghi đè dữ liệu.
