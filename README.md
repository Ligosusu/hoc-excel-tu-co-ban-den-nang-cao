# Học Excel từ cơ bản đến nâng cao

> **English summary:** This repository is a practical Vietnamese-language Excel learning guide for office workers and small and medium-sized enterprises (SMEs). The existing lessons cover foundational tables, references, number/date formatting, sorting and filtering; common formulas and lookups; data cleaning and validation; and PivotTables and charts. The new advanced series adds structured tables and named ranges, dynamic array formulas, Power Query, advanced PivotTable analysis, input controls, audit and reconciliation, what-if analysis, dashboard design, error-proofing and refresh governance, and workbook performance. Each new chapter includes step-by-step guidance, illustrative Vietnamese SME scenarios, locale-aware formula notes, exercises with detailed answers, common pitfalls, and ready-to-use checklists.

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

## Chuyên đề nâng cao

- [23. Structured Tables và Named Ranges](docs/nang-cao/23-structured-tables-va-named-ranges.md) — Biến vùng dữ liệu và tham số thành đối tượng có tên, tự mở rộng và dễ bàn giao.
- [24. Dynamic formulas và vùng spill](docs/nang-cao/24-dynamic-formulas-va-spill.md) — Lọc, sắp xếp, loại trùng bằng mảng động và kiểm soát lỗi spill.
- [25. Power Query: nhập, chuẩn hóa và refresh](docs/nang-cao/25-power-query-nap-chuan-hoa-va-refresh.md) — Nối file, định kiểu, merge danh mục và kiểm soát làm mới dữ liệu.
- [26. PivotTables nâng cao và mô hình dữ liệu](docs/nang-cao/26-pivottables-mo-hinh-du-lieu-va-kiem-soat.md) — Phân tích đa chiều, measure, slicer và đối chiếu tổng hợp.
- [27. Data Validation nâng cao](docs/nang-cao/27-data-validation-kiem-soat-dau-vao.md) — Kiểm soát danh mục, ngày/số, dữ liệu dán và xử lý ngoại lệ.
- [28. Audit và reconciliation](docs/nang-cao/28-audit-reconciliation-va-kiem-tra-dau-cuoi.md) — Kiểm tra đầy đủ, duy nhất, hợp lệ, chính xác và giải thích chênh lệch.
- [29. What-if analysis](docs/nang-cao/29-what-if-analysis-goal-seek-data-tables.md) — Dùng Goal Seek, Scenario Manager, Data Tables và ghi rõ giả định.
- [30. Dashboard cho SME](docs/nang-cao/30-dashboard-thiet-ke-kpi-va-ke-chuyen-du-lieu.md) — Chọn KPI, biểu đồ, bộ lọc và cách diễn giải có trách nhiệm.
- [31. Error-proofing, refresh và governance](docs/nang-cao/31-error-proofing-refresh-va-governance.md) — Phân vai, kiểm soát refresh, log thay đổi và bàn giao workbook.
- [32. Tối ưu hiệu năng workbook](docs/nang-cao/32-performance-workbook-toi-uu-va-chan-doan.md) — Đo, tìm nút thắt, cải thiện và kiểm thử hồi quy.
