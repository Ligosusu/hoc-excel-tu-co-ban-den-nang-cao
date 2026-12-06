# 25. Power Query: nhập, chuẩn hóa, ghép và làm mới dữ liệu có quy trình

## Mục tiêu học tập

Xây quy trình ETL lặp lại bằng giao diện Power Query: lấy dữ liệu từ nhiều file, làm sạch kiểu dữ liệu, ghép danh mục, ghi lại bước và refresh có kiểm soát.

## Tình huống và giả định minh họa

Một SME phân phối ở Hà Nội nhận ba file đơn hàng CSV từ chi nhánh mỗi tuần. Tên cột tương đương nhưng khác viết hoa, ngày có lúc là ngày Excel có lúc là chuỗi; mục tiêu là kết hợp và chuẩn hóa, không chỉnh từng file bằng tay. Tất cả tên, dữ liệu và con số dưới đây là giả định.

## Lý thuyết và khung tư duy

Power Query là công cụ nhập và biến đổi dữ liệu trong Excel/Power BI, lưu các bước thành chuỗi có thể chạy lại. Khung tư duy ETL gồm Extract (lấy dữ liệu), Transform (chuẩn hóa), Load (nạp đầu ra). Query không phải là bản sao sống tức thời: nó ghi lại các bước và chỉ cập nhật đầu ra khi Refresh. Đó là ưu điểm về khả năng lặp, nhưng cũng đòi hỏi quy trình refresh, nguồn ổn định và kiểm thử rõ ràng.

Các bước Power Query được thực hiện theo thứ tự; một bước đổi tên cột quá sớm có thể làm bước sau tham chiếu tới tên không còn tồn tại. Applied Steps là nhật ký có thể đọc và chỉnh, không phải hộp đen. Mỗi bước nên làm một việc có ý nghĩa: chọn cột, chuẩn hóa tiêu đề, đổi kiểu, lọc dòng trống, ghép danh mục. Tránh xóa lỗi im lặng hoặc lọc bỏ dòng không hiểu trước khi lưu lại bằng chứng.

Append nối các bảng cùng cấu trúc theo chiều dọc, thích hợp nối file tháng/chi nhánh. Merge ghép cột theo khóa giống VLOOKUP hoặc join, cần chọn kiểu ghép phù hợp và xác minh khóa duy nhất. Merge một danh mục có khóa trùng có thể nhân dòng; đây là một lỗi tổng hợp nghiêm trọng. Group By tổng hợp hàng chi tiết. Mẫu nguồn thư mục thường sử dụng bước Combine Files; mọi file cần cùng cấu trúc, hoặc cần logic xử lý biến thể có chủ đích.

Power Query có thể suy luận kiểu dữ liệu, nhưng không hiểu đầy đủ ngữ cảnh nghiệp vụ. Ngày `03/04/2026` có thể là 3 tháng 4 hoặc 4 tháng 3 theo locale. Chọn Change Type → Using Locale khi chuyển chuỗi ngày/tiền; kiểm tra mẫu đã biết. Decimal separator, dấu âm, ký hiệu tiền tệ, mã có số 0 đầu đều phải xử lý có chủ đích. Mã hàng nên là Text, không phải số nếu cần giữ định dạng và số 0 đầu.

## Dữ liệu mẫu

| Tệp giả định | Các cột | Vấn đề cần xử lý |
|---|---|---|
| ChiNhanh_Bac.csv | MaDon, NgayDat, MaHang, SoLuong | Ngày dạng dd/MM/yyyy |
| ChiNhanh_Nam.csv | madon, ngaydat, mahang, soluong | Tiêu đề viết thường |
| ChiNhanh_Trung.csv | MaDon, NgayDat, MaHang, SoLuong | Có một dòng trống cuối |

Nguồn minh họa: `Data\DonHang\` trong thư mục dùng thử. Không đưa dữ liệu khách hàng thật lên dịch vụ công cộng khi không có phê duyệt. Mẫu bài giả định mỗi `MaDon` duy nhất trong file; nếu đơn có nhiều dòng hàng, khóa giao dịch nên là khóa dòng, không phải chỉ mã đơn.

## Công thức hoặc thao tác trọng tâm

Power Query không yêu cầu viết công thức Excel cho mọi bước; dùng UI rồi xem Formula Bar hoặc Advanced Editor để hiểu M code. Ví dụ bước đổi tên có thể được ghi như `Table.RenameColumns(Source,{{"madon","MaDon"}}, MissingField.Ignore)`; cấu trúc cụ thể do Query tạo. `MissingField.Ignore` có thể giúp chịu khác biệt tiêu đề nhưng không nên dùng để che thiếu cột cốt lõi. Trong Excel, dấu phân cách công thức theo locale (`;` hoặc `,`) không phải dấu phân cách cú pháp M; không sửa dấu M theo thói quen công thức ô. Luôn thao tác bản sao trước khi viết hoặc sửa M code.

### Thiết kế query từng bước

1. Đặt tất cả file thử trong thư mục nguồn riêng, không trộn file tạm, bản archive hoặc file đầu ra của chính query. Dùng Data → Get Data → From File → From Folder. Trước khi Combine, lọc danh sách file theo phần mở rộng và tên mẫu; nếu thư mục chứa file tổng hợp đầu ra, có nguy cơ query đọc lại sản phẩm của nó.
2. Mở Transform Data. Kiểm tra preview, tiêu đề, encoding tiếng Việt, dấu phân tách cột và dòng tiêu đề. Đổi tên các biến thể về một lược đồ chuẩn. Nếu một file thiếu trường bắt buộc, quyết định có gắn cờ lỗi hay loại có lý do; không tự điền 0 nếu 0 có ý nghĩa khác “không biết”.
3. Xóa dòng hoàn toàn rỗng, nhưng giữ bảng ghi nhận số dòng bị loại. Chọn kiểu từng cột: mã là Text, số lượng là Whole Number nếu phù hợp, ngày dùng locale nguồn đã thống nhất. Kiểm tra các giá trị Error trước khi nạp. Khi một giá trị lỗi chuyển kiểu, dùng Replace Errors chỉ sau khi đã có quy tắc xử lý được phê duyệt.
4. Nối các file cùng lược đồ bằng Append hoặc kết quả Combine Files. So sánh số dòng đầu vào của từng file với số dòng sau khi nối, ghi nhận tên file nguồn (source name) để truy vết. Không dùng Merge để nối dòng; Merge là phép ghép cột theo khóa.
5. Nếu cần gắn tên hàng, Merge với danh mục bằng `MaHang`. Đặt kiểu join rõ ràng (thường Left Outer để giữ mọi giao dịch), chọn khóa đã chuẩn hóa kiểu và khoảng trắng. Mở cột bảng lồng, chỉ mở rộng trường cần. Đếm số dòng trước/sau Merge; nếu số dòng tăng bất thường, kiểm tra danh mục có nhiều dòng cho một mã. Tạo danh sách mã không tìm thấy làm ngoại lệ xử lý.
6. Đặt query đầu ra có tên như `q_DonHang_Chuan`; chọn Load To Table hoặc Data Model theo mục tiêu. Không nạp mọi query trung gian lên sheet nếu không cần. Tạo sheet `README_Data` ghi đường dẫn nguồn tương đối, thời điểm refresh, chủ sở hữu và quy tắc lỗi. Quyền truy cập nguồn file cần được xác minh trên máy người dùng.
7. Chạy Refresh All và so sánh tổng số dòng, số mã chưa khớp, tổng số lượng với báo cáo nguồn. Di chuyển một file kiểm thử, đổi một ngày, thêm một giao dịch mới rồi refresh để xác nhận query đáp ứng. Sau test, đưa file về vị trí và refresh lại.

### Mẫu kiểm soát refresh

| Kiểm soát | Trước refresh | Sau refresh | Người xác nhận |
|---|---|---|---|
| Số file nguồn | Ghi nhận số file | Đối chiếu số file dự kiến | Nhân viên nhập |
| Tổng dòng | Theo báo cáo từng chi nhánh | Khớp hoặc có giải thích | Chủ query |
| Mã không khớp | Danh sách ngoại lệ cũ | Điều tra mã mới | Vận hành |
| Tổng số lượng | Tổng chi nhánh | Đối chiếu bảng nạp | Người rà soát |

### Thiết kế xử lý ngoại lệ

Dữ liệu không hợp lệ cần đi vào một lối ra kiểm tra được. Có thể tạo query riêng lọc giá trị lỗi, mã hàng không khớp, ngày rỗng hoặc số lượng âm ngoài quy tắc; ghi số lượng, nguồn file, mã dòng nếu có. Không xóa hàng ngoại lệ nếu báo cáo cuối trông “đẹp” hơn. Nếu nghiệp vụ xác nhận một dòng là sai, lưu quyết định và người chấp thuận ở quy trình vận hành, không chỉ sửa trực tiếp trong Query Editor mà không dấu vết.

Mỗi bước biến đổi nên có tên mô tả thay vì `Changed Type1`, `Removed Columns2`. Cập nhật schema là thay đổi cần kiểm thử: thêm cột có thể vô hại, đổi tên cột có thể làm query lỗi. Tách query nguồn, query staging và output làm giảm lặp. Tuy vậy, không xây framework phức tạp cho một file ba dòng; mức kiểm soát tương xứng với rủi ro, dung lượng và số người sử dụng.

## Bài tập thực hành

Tạo query thư mục từ ba file giả định; chuẩn hóa bốn tiêu đề và kiểu dữ liệu, Append thành một bảng, rồi Merge với bảng `DanhMucHang` có hai cột MaHang, TenHang. Trong danh mục thử thêm hai hàng trùng cùng một mã; ghi lại cách phát hiện việc nhân dòng. Thêm file thứ tư và refresh.

## Đáp án và giải thích chi tiết

Query sau Append phải chứa tổng số dòng dữ liệu thực của ba file, bỏ đúng dòng trống đã định nghĩa nhưng không vô tình loại dòng có nội dung. Ghi nhận source file giúp phân biệt bản ghi. Sau Merge, so sánh số dòng đầu và cuối; nếu cùng một mã có hai hàng trong danh mục, một giao dịch có thể xuất hiện hai lần. Tạo kiểm tra Group By MaHang, đếm số dòng và lọc count lớn hơn 1 ở danh mục; giải quyết khóa trùng ở chủ dữ liệu, không `Remove Duplicates` mù quáng. Khi thêm file thứ tư đúng schema, Refresh All phải tăng dòng theo số giao dịch hợp lệ. Kiểm tra ngày bằng giá trị đã biết, nhất là `03/04/2026`, để xác nhận locale được diễn giải đúng.

## Lỗi thường gặp và cách khắc phục

Lỗi “couldn’t find file” thường do đường dẫn, quyền hoặc tên tệp; không phải lúc nào refresh lại cũng đủ. Credential/Privacy Levels có thể chặn kết hợp nguồn; chỉ chọn mức phù hợp chính sách dữ liệu, không tắt kiểm soát để né lỗi. Locale sai làm đảo ngày hoặc đổi dấu thập phân; so sánh một số mẫu với chứng từ nguồn. Mã dạng số mất số 0 đầu sau tự động type detection. Merge tăng dòng nếu khóa phía danh mục không duy nhất; tổng tiền bị nhân. Một query refresh thành công vẫn có thể trả kết quả sai nếu nguồn thiếu file hoặc cột bị đổi; cần kiểm tra số file và tổng đối chiếu mỗi lần.

## Checklist dùng ngay

- [ ] Tách file nguồn, staging, output và archive; lọc đúng file đầu vào.
- [ ] Lược đồ, encoding và locale ngày/số được xác nhận bằng mẫu đã biết.
- [ ] Mã giữ kiểu Text; kiểm tra mã thiếu và khóa trùng trước Merge.
- [ ] Ghi nhận số dòng/tổng trước-sau; xem riêng ngoại lệ, không xóa im lặng.
- [ ] Refresh trên tài khoản/máy đích; ghi chủ sở hữu, nguồn, ngày và kết quả.

## Khung áp dụng cho SME: từ thử nghiệm đến vận hành

### Nguyên tắc sử dụng dữ liệu mẫu

Các mã, ngày, giá trị và tình huống của chương này chỉ là giả định minh họa. Không dùng chúng làm căn cứ định giá, thuế, lương, kế toán, quyết định tín dụng hoặc dự báo. Khi thay bằng dữ liệu thật, xác định chủ sở hữu, nguồn hợp pháp, kỳ, đơn vị đo, trạng thái giao dịch và quy tắc loại trừ. Lưu một bản mẫu đã ẩn danh cho test; không chụp màn hình chứa thông tin khách hàng vào tài liệu dùng chung.

### Kiểm thử theo ba lớp

Thứ nhất, kiểm thử đơn vị: chọn một vài dòng và tự tính tay, dùng số nhỏ để dò từng thành phần. Thứ hai, kiểm thử tổng hợp: so tổng, số dòng, số mã duy nhất và ngày đầu/cuối với nguồn độc lập. Thứ ba, kiểm thử tình huống biên: ô trống, giá trị 0, dòng trùng, mã chưa biết, ngày ở ranh giới tháng, ký tự khoảng trắng và nguồn không có bản ghi. Ghi lại đầu vào, kết quả kỳ vọng, kết quả thực tế, người chạy và quyết định xử lý. Một test “đúng” cần có kết quả mong đợi trước khi chạy, không chỉ nhìn đầu ra rồi gọi là hợp lý.

### Locale, định dạng và công thức

Trong workbook này, ví dụ tên hàm viết bằng tiếng Anh và dấu phẩy làm dấu phân cách như tài liệu gốc của repo. Trên một số máy thiết lập vùng Việt Nam, Excel dùng dấu chấm phẩy giữa đối số. Đổi dấu phân cách đối số khi gõ công thức nếu Excel yêu cầu; không đổi dấu thập phân, định dạng ngày, CSV delimiter, cú pháp Power Query M, DAX hoặc chuỗi văn bản theo một quy tắc duy nhất. Ngày hiển thị `03/04/2026` cần xác nhận là ngày 3 tháng 4 hay 4 tháng 3; định dạng hiển thị không tự sửa kiểu dữ liệu. Số có dấu chấm/phẩy hoặc ký hiệu tiền gõ thành chuỗi cần được kiểm tra trước khi tính. Excel bản địa hóa có thể đổi tên hàm; dùng công cụ gợi ý hàm của phiên bản đang chạy.

### Quy trình duyệt thay đổi

1. Nêu thay đổi và lý do; ghi file, sheet, cột hoặc query liên quan. Đánh dấu ai yêu cầu và ai phê duyệt.
2. Sao chép workbook, thay đổi trên bản thử nghiệm, không ghi đè bản phát hành đang dùng.
3. Chạy các ca kiểm thử đã định trước và đối chiếu với nguồn/phiên bản trước.
4. Rà soát độc lập bởi người hiểu quy trình; ghi rõ phần nào chưa thể kiểm tra.
5. Phát hành bản mới với phiên bản/ngày, hướng dẫn refresh và cách quay lại bản ổn định.

### Bảng log thử nghiệm dùng ngay

| Mã test | Đầu vào / thao tác | Kết quả kỳ vọng | Kết quả thực tế | Người kiểm | Trạng thái |
|---|---|---|---|---|---|
| T-01 | Dữ liệu hợp lệ | Kết quả tính đúng | Ghi lại giá trị | Người lập | Chờ/Đạt |
| T-02 | Dòng trống hoặc 0 | Cảnh báo theo quy tắc | Ghi lỗi nếu có | Người kiểm | Chờ/Đạt |
| T-03 | Thêm bản ghi ở cuối | Công thức/nguồn mở rộng | Đối chiếu tổng | Người lập | Chờ/Đạt |
| T-04 | Mã lạ hoặc trùng | Ngoại lệ được chỉ ra | Ghi người xử lý | Người kiểm | Chờ/Đạt |

### Mẫu bàn giao ngắn

- Tệp này dùng cho mục tiêu nào và ai là chủ sở hữu?
- Nguồn ở đâu, đến kỳ/ngày nào, ai có quyền truy cập?
- Cột nào do người dùng nhập, cột nào do công thức/query tạo?
- Bước refresh theo thứ tự nào; tiêu chí nào phải đạt trước khi phát hành?
- Trường hợp lỗi cần dừng, lưu log và liên hệ ai?
- Phiên bản Excel tối thiểu, locale kiểm thử và giới hạn đã biết là gì?

Tài liệu hóa câu trả lời ngay trong sheet hướng dẫn hoặc kho lưu trữ được nhóm thống nhất. Nếu một câu trả lời phụ thuộc chính sách nội bộ, ghi “xác nhận với chủ nghiệp vụ” thay vì tự suy diễn. Workbook chỉ hữu ích khi người khác có thể tái tạo kết quả và biết khi nào không nên tin kết quả.
