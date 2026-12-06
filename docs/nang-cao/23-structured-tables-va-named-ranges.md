# 23. Structured Tables và Named Ranges: nền móng cho mô hình Excel dễ mở rộng

## Mục tiêu học tập

Chuyển vùng dữ liệu và địa chỉ rời rạc thành các đối tượng có tên, tự mở rộng và dễ đọc; giảm lỗi khi thêm dòng, sao chép công thức hoặc bàn giao workbook.

## Tình huống và giả định minh họa

Một nhà phân phối đồ gia dụng tại Bình Dương có bảng 4.000 dòng bán hàng từ nhiều cửa hàng. Mỗi tuần nhân viên dán thêm đơn mới; báo cáo cũ dùng địa chỉ kiểu A2:G4001 nên đôi khi bỏ sót các đơn vừa thêm. Mọi số liệu dưới đây là giả định minh họa, không đại diện cho doanh nghiệp thật.

## Lý thuyết và khung tư duy

Excel Table là vùng dữ liệu có tiêu đề, bộ lọc và tên đối tượng; khác với việc chỉ tô màu một vùng, Table có thể tự mở rộng khi thêm dòng ngay dưới bảng và cung cấp structured reference. Ví dụ `DonHang[Doanh thu]` diễn đạt “cột Doanh thu của bảng DonHang”, thay vì “cột G từ dòng 2 đến 4001”. Structured reference thường tự cập nhật khi đổi tên cột hoặc thêm cột. Trong công thức ở dòng của bảng, `[@[Số lượng]]` chỉ cột cùng dòng; `DonHang[Doanh thu]` chỉ toàn bộ cột dữ liệu. Ký hiệu ngoặc vuông nhiều tầng là hợp lệ khi tiêu đề có khoảng trắng.

Named Range là tên gán cho một ô hoặc vùng, chẳng hạn `TyLeVAT_GiaDinh` trỏ tới một ô giả định trên trang `ThamSo`. Tên giúp công thức có ngữ nghĩa, giảm nhầm lẫn địa chỉ và làm nguồn Data Validation dễ quản trị. Tên có thể ở cấp workbook hoặc worksheet; hai phạm vi cùng tên có thể gây khó hiểu. Table name và column name cũng là một loại định danh có phạm vi workbook. Dùng tên mô tả, không dùng tên giống địa chỉ ô như `AB12`, tránh dấu cách, và thống nhất cách viết không dấu để đồng đội dễ gõ.

Tư duy nền tảng là chia workbook thành ba lớp: dữ liệu giao dịch dạng bảng chuẩn, tham số/định nghĩa nghiệp vụ được đặt tên, và báo cáo tiêu thụ hai lớp đó. Không dùng tên để che giấu dữ liệu bẩn; không đặt công thức tham số trong từng ô không có giải thích; không biến mỗi tháng thành một sheet nguồn riêng nếu có thể nối thành một bảng có cột Tháng. Một tên tốt nói rõ vai trò và đơn vị, ví dụ `NguongTonCanhBao` thay vì `GiaTri1`.

## Dữ liệu mẫu

| MaDon | Ngay | CuaHang | MaHang | SoLuong | DonGia | DoanhThu |
|---|---|---|---|---:|---:|---:|
| DH-2601 | 03/06/2026 | HCM-01 | GD-10 | 2 | 850000 | 1700000 |
| DH-2602 | 03/06/2026 | BD-02 | GD-22 | 1 | 1250000 | 1250000 |
| DH-2603 | 04/06/2026 | HCM-01 | GD-10 | 3 | 850000 | 2550000 |

Các con số, mã và ngày ở đây đều giả định phục vụ học tập. Chọn vùng, nhấn Ctrl+T, xác nhận bảng có tiêu đề, rồi tại Table Design đặt tên `DonHang`. Tên cột nên rõ, không trùng và không có ô tiêu đề trống. Định dạng ngày/tiền chỉ là cách hiển thị; ngày phải là giá trị ngày thực và số tiền phải là số, không phải chuỗi có ký hiệu tiền tệ gõ kèm.

## Công thức hoặc thao tác trọng tâm

Trong cột DoanhThu nhập `=[@SoLuong]*[@DonGia]`; Excel tự điền công thức xuống cả cột tính toán. Tổng doanh thu là `=SUM(DonHang[DoanhThu])`. Tỷ lệ giả định đặt tại `ThamSo!B2`, chọn ô, hộp Name Box gán tên `TyLeGiamGia`. Sau đó có thể viết `=[@DoanhThu]*(1-TyLeGiamGia)` nếu nghiệp vụ cho phép. Trong Excel thiết lập dấu phẩy, đối số hàm nhiều điều kiện dùng dấu phẩy, ví dụ `=SUMIFS(DonHang[DoanhThu],DonHang[CuaHang],"HCM-01")`; ở nhiều thiết lập Việt Nam, dấu chấm phẩy thay cho dấu phẩy: `=SUMIFS(DonHang[DoanhThu];DonHang[CuaHang];"HCM-01")`. Structured reference không đổi theo dấu phân cách. Tên hàm thường viết tiếng Anh ở các bản Excel hiện đại nhưng còn tùy ngôn ngữ cài đặt.

### Thực hiện từng bước

1. Lưu một bản sao thử nghiệm; kiểm tra dòng tiêu đề, dòng tổng cộng ở giữa dữ liệu, ô gộp và hàng trống. Table cần một hàng tiêu đề duy nhất, mỗi tiêu đề một tên, từng hàng là một bản ghi và từng cột là một thuộc tính. Nếu dữ liệu hiện có các tiêu đề lặp như “Số lượng” hai lần, đổi thành “SL đặt” và “SL giao” trước khi tạo bảng.
2. Chọn vùng liên tục, bấm Ctrl+T (hoặc Insert → Table), xác nhận “My table has headers”. Kiểm tra vùng Excel nhận diện trước khi đồng ý, nhất là khi quanh dữ liệu có ghi chú hoặc tổng phụ. Vào Table Design, đặt tên `DonHang`, tên không có dấu cách. Chỉ dùng một bảng cho dữ liệu giao dịch có cùng lược đồ; không đưa dòng tổng vào thân bảng.
3. Gõ công thức vào cột tính toán ngay trong bảng. Chọn một dòng kiểm thử và tính nhẩm độc lập; sau đó xem Excel tự sao chép công thức xuống. Nếu mỗi dòng hiện công thức khác nhau, tìm ô bị sửa tay và khôi phục công thức chuẩn. Hạn chế trộn công thức với số cố định trong một cột.
4. Tạo một sheet `ThamSo`, ghi tên, giá trị, đơn vị, ngày hiệu lực và người xác nhận. Mở Formulas → Name Manager → New, chọn phạm vi workbook khi tên dùng ở nhiều sheet, nhập tên có ngữ nghĩa và trỏ tới đúng ô. Xem lại “Refers to” để chắc rằng không còn tham chiếu tới tệp cũ hoặc `#REF!`.
5. Tạo tên cho vùng danh mục nếu cần, ưu tiên tên bảng như `DanhMucHang[MaHang]` thay vì một vùng cố định. Thử thêm một mã mới ở cuối danh mục và xác nhận nguồn danh sách hoặc công thức liên quan nhận được mã mới. Không đặt named range trỏ tới toàn cột nếu công thức lặp hàng trăm nghìn lần gây tải không cần thiết.
6. Thay dần địa chỉ ô bằng structured reference trong công thức tính tổng và báo cáo, rồi chạy phép đối chiếu cũ-mới. Excel có các lựa chọn cú pháp như `DonHang[DoanhThu]` cho dữ liệu, `DonHang[#Data]` cho thân bảng, `DonHang[#Headers]` cho tiêu đề và `DonHang[#Totals]` cho dòng tổng nếu có. Chỉ dùng cú pháp cần thiết để người sau đọc được.
7. Thử thêm một đơn ở ngay dưới bảng, cập nhật một tên cột và lọc bảng. Xác minh công thức tính toán tự mở rộng, tổng vẫn bao gồm giao dịch mới và tên vẫn trỏ đúng. Lưu workbook, đóng mở lại, kiểm tra Name Manager và các công thức liên kết.

### Cách đọc kết quả

Table giúp thêm dòng an toàn hơn nhưng không tự kiểm tra tính hợp lệ của nội dung. Một dòng có mã mặt hàng không tồn tại vẫn được tính doanh thu; cần danh mục, validation và kiểm soát riêng. Structured reference có thể trông dài hơn A1 nhưng biểu đạt ý nghĩa, tự co giãn và ít lệch vùng khi đồng nghiệp chèn cột. Named range làm công thức dễ đọc nếu tên có định nghĩa thống nhất; quá nhiều tên tạm, tên trùng phạm vi hoặc tên đặt cho từng ô lại tạo gánh nặng bảo trì. Hãy dùng đối tượng có tên cho đầu vào quan trọng, không đặt tên cho mọi ô vô nghĩa.

### Kiểm thử thay đổi cấu trúc

Thực hiện ba kiểm thử: thêm một giao dịch có mã đơn mới, chèn một cột phụ vào giữa bảng, và đổi tên cột doanh thu thành một tên thống nhất. So sánh kết quả tổng với `SUM` trên vùng hiển thị sau mỗi thao tác; lưu lại tên vùng trước và sau. Nếu dùng công thức bên ngoài bảng hoặc biểu đồ, xác nhận chúng vẫn lấy đủ dòng. Thử mở workbook trên một phiên bản Excel mà nhóm thực sự sử dụng; structured reference hỗ trợ lâu đời nhưng cú pháp cụ thể có thể khác khi tương tác với phần mềm bảng tính khác.

### Mẫu quản trị bảng và tên

| Đối tượng | Quy tắc đặt | Chủ sở hữu | Rà soát |
|---|---|---|---|
| Bảng nguồn | `DonHang`, `DanhMucHang` | Người quản dữ liệu | Khi đổi cột |
| Tham số | `NguongTonCanhBao` | Trưởng vận hành | Khi đổi chính sách |
| Cột tính toán | Một công thức nhất quán | Chủ workbook | Mỗi lần thêm logic |

Tên gọi phải giải thích được trong từ điển dữ liệu. Khi đổi định nghĩa, ghi ngày hiệu lực và nơi các báo cáo phụ thuộc. Nếu workbook phục vụ quyết định tài chính, số liệu minh họa không thay thế phê duyệt nghiệp vụ, chứng từ hay rà soát chuyên môn.

## Bài tập thực hành

Tạo Table từ dữ liệu ba dòng ở trên, thêm dòng `DH-2604`, `05/06/2026`, `BD-02`, `GD-22`, số lượng 2, đơn giá 1.250.000. Đặt công thức doanh thu dạng structured reference, cộng cả bảng và đặt tên một ngưỡng tồn giả định là `NguongTonCanhBao`. Kiểm tra xem tổng có tăng 2.500.000 hay không và giải thích vì sao một Named Range tốt cần có đơn vị hoặc mô tả đi kèm.

## Đáp án và giải thích chi tiết

Công thức dòng mới trả 2.500.000 vì `2 × 1.250.000`. Tổng ba dòng đầu là 5.500.000; sau khi thêm đơn tổng kỳ vọng 8.000.000. Công thức tổng `=SUM(DonHang[DoanhThu])` mở rộng theo Table. Tạo `ThamSo!B3` chứa ví dụ 5, Name Manager trỏ `NguongTonCanhBao` tới ô đó; trong tài liệu ghi đơn vị là “sản phẩm” và phạm vi áp dụng. Không nên ghi cố định 5 vào từng công thức: thay đổi chính sách sẽ cần sửa nhiều nơi, dễ tạo hai ngưỡng khác nhau. Nếu kết quả không đổi, kiểm tra dòng mới có thực sự nằm trong Table, giá trị số lượng và đơn giá là số, và công thức vùng trỏ đúng bảng.

## Lỗi thường gặp và cách khắc phục

Hay nhầm Table với định dạng màu, nhưng định dạng không biến một vùng thành đối tượng bảng. Thêm dòng cách một hàng trống có thể không mở rộng bảng; thêm dưới dòng tổng hoặc dán nhiều khối có thể tạo cấu trúc khó đoán. Tên cột có khoảng trắng hoặc ký tự đặc biệt đòi hỏi cú pháp ngoặc vuông chính xác; để Excel tự hoàn tất tham chiếu rồi xem lại công thức. Name Manager có thể giữ tên cũ trỏ đến địa chỉ sai sau khi xóa sheet; rà soát `#REF!` sau thay đổi. Một số công thức được sao chép từ ngoài Table không trở thành cột tính toán chuẩn. Đừng xóa dữ liệu gốc chỉ vì Table nhìn gọn hơn; luôn duy trì nơi nhận dữ liệu, quy trình sao lưu và phép đối chiếu.

## Checklist dùng ngay

- [ ] Tiêu đề duy nhất, không ô gộp, không dòng tổng chen vào dữ liệu.
- [ ] Tên bảng và tên cột rõ ràng, được thống nhất với nhóm.
- [ ] Công thức cột tính toán đồng nhất; thử thêm dòng mới.
- [ ] Named Range trỏ đúng ô, có đơn vị, chủ sở hữu và ngày hiệu lực.
- [ ] Đối chiếu tổng trước/sau khi đổi cấu trúc; lưu bản gốc.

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
