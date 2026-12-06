# 26. PivotTables nâng cao: mô hình dữ liệu, phân tích đa chiều và đối chiếu

## Mục tiêu học tập

Thiết kế PivotTable có nguồn dữ liệu bền vững, dùng Data Model khi thích hợp, xây phân tích đa chiều và kiểm tra tổng sau lọc, refresh hoặc cập nhật nguồn.

## Tình huống và giả định minh họa

Một nhà bán buôn thực phẩm giả định có 30.000 dòng giao dịch, bảng hàng hóa, cửa hàng và lịch. Quản lý cần doanh thu theo tháng, vùng, nhóm hàng, đồng thời phân biệt tổng doanh số và giá trị đơn bình quân. Số liệu hoàn toàn minh họa.

## Lý thuyết và khung tư duy

PivotTable là lớp tổng hợp tương tác: kéo trường vào Rows, Columns, Values, Filters để nhóm dữ liệu mà không viết công thức cho từng nhóm. PivotTable thông thường dựa trên một vùng hoặc Table; PivotCache lưu ảnh chụp nguồn nên cần Refresh sau khi nguồn thay đổi. Nếu nguồn là Table, thêm dòng thường mở rộng nguồn tốt hơn, nhưng PivotTable vẫn cần refresh. Một PivotTable sai kiểu dữ liệu có thể hiển thị Count thay Sum; hiển thị đẹp không đồng nghĩa với kết quả đúng.

Mô hình dữ liệu (Data Model) phù hợp khi có nhiều bảng quan hệ: fact giao dịch chứa sự kiện và khóa, dimension chứa thuộc tính mô tả như cửa hàng, mặt hàng, lịch. Quan hệ thường là một-nhiều từ dimension có khóa duy nhất sang fact có thể lặp khóa. Không nối bảng vào fact nếu việc nối làm nhân bản hàng. Khi dùng Data Model, một số tính năng bố cục và công thức khác với PivotTable thường; Excel Data Model dùng DAX cho measure, khác công thức ô và M trong Power Query.

Sum of Revenue là tổng doanh thu; Average of Revenue là trung bình trên từng dòng, không nhất thiết là giá trị đơn bình quân nếu một đơn có nhiều dòng. Tỷ lệ như biên lợi nhuận cần tính từ tổng lợi nhuận chia tổng doanh thu, không lấy trung bình tỷ lệ từng dòng trừ khi đó mới là định nghĩa. Calculated Field cổ điển có giới hạn; Data Model measure cho phép định nghĩa theo ngữ cảnh lọc. Nên viết định nghĩa KPI bằng lời trước khi chọn phép tính.

Slicer và Timeline là bộ lọc trực quan. Một slicer có thể kết nối nhiều PivotTable nếu cùng cache/mô hình; kiểm tra Report Connections. Grouping ngày hoạt động tốt khi cột ngày là ngày thực, không lẫn text, lỗi hoặc ô trống. Nếu năm tài chính khác năm dương lịch, đừng nhóm tháng một cách ngây thơ; dùng bảng lịch có thuộc tính kỳ tài chính.

## Dữ liệu mẫu

| FactDonHang | Giá trị mẫu | Dimension liên quan |
|---|---:|---|
| MaDong | L-001 | Khóa dòng bán hàng |
| Ngay | 15/05/2026 | Lịch: tháng, quý |
| MaCuaHang | CH-01 | Cửa hàng: vùng |
| MaHang | HH-10 | Hàng: nhóm |
| SoLuong / DoanhThu | 4 / 2.400.000 | Measure cần định nghĩa |

Bảng và con số là giả định phục vụ hướng dẫn. Kiểm tra quan hệ: mã cửa hàng phải có một bản ghi trong dimension; fact có thể lặp CH-01 nhiều lần. Đảm bảo mỗi dòng fact có đúng khóa và quy tắc ghi nhận doanh thu nhất quán.

## Công thức hoặc thao tác trọng tâm

PivotTable thường: Insert → PivotTable, nguồn `DonHang` Table; kéo `KhuVuc` vào Rows, `Thang` vào Columns, `DoanhThu` vào Values và chọn Sum. Trong Data Model có thể tạo measure DAX `TongDoanhThu := SUM(FactDonHang[DoanhThu])`; cú pháp DAX và dấu phân cách có thể thay theo locale, dùng chức năng tạo measure để Excel gợi ý. Excel formula separators (`;` hoặc `,`) không nên áp dụng máy móc vào DAX. Tỷ lệ có trọng số dùng phép chia tổng: `=DIVIDE([TongLoiNhuan],[TongDoanhThu])` trong DAX nếu môi trường hỗ trợ; xác minh định nghĩa và xử lý mẫu số 0.

### Xây bảng tổng hợp đáng tin cậy

1. Chuẩn hóa dữ liệu thành một dòng cho mỗi sự kiện bán, có khóa dòng duy nhất, ngày thực, mã hàng/cửa hàng, số lượng và số tiền. Nếu giao dịch có nhiều dòng, đừng dùng mã đơn làm khóa dòng duy nhất. Lưu raw source riêng; PivotTable không thay thế nhật ký giao dịch.
2. Chuyển vùng thành Table và rà soát kiểu dữ liệu, giá trị trống, số âm, ngày lỗi. So tổng doanh thu với một phép SUM độc lập trước khi tạo Pivot. Nếu dùng nhiều bảng, tải chúng vào Data Model và tạo dimension trước, bảo đảm khóa duy nhất ở phía dimension; tạo quan hệ rõ ràng và xác minh hướng lọc.
3. Tạo PivotTable từ Table/Data Model. Đặt trường phân loại ở Rows/Columns, số cần tính ở Values. Mở Value Field Settings để chọn Sum, Count, Average; đổi tên hiển thị rõ, ghi đơn vị. Đừng tin mặc định. Khi Excel chọn Count, tìm ô text, lỗi, ô trống hoặc số được lưu dạng chuỗi.
4. Chọn kiểu số hiển thị (đồng, nghìn đồng, số lẻ) bằng Number Format của field, không gõ chữ vào dữ liệu nguồn. Nếu báo cáo dùng triệu đồng, nêu đơn vị trong tiêu đề. Tạo một sheet định nghĩa KPI, ví dụ “doanh thu đã ghi nhận gồm/không gồm khoản nào”.
5. Dùng date field thực hoặc dimension lịch. Với kỳ tài chính, thêm cột Năm tài chính/Tháng tài chính theo quy tắc đã được kế toán xác nhận; không gán tháng dựa trên text hiển thị. Kiểm tra số ngày bị thiếu và năm nhuận nếu phân tích ngày. Slicer nên có tên dễ hiểu, lựa chọn mặc định có chủ đích.
6. Nếu Data Model, viết measure thay cho cột tính toán lặp khi logic tổng hợp phụ thuộc filter context. Tạo measure tổng doanh thu, số lượng, lợi nhuận và KPI cần thiết; tài liệu hóa đơn vị. Test một lát cắt đơn hàng/cửa hàng và tính tay. Không làm measure chứa logic chính sách không rõ người phê duyệt.
7. Refresh All sau khi thay nguồn; nếu có nhiều PivotTable, kiểm tra từng pivot/cùng cache. So tổng theo mọi lát cắt với total nguồn, kiểm tra lựa chọn slicer và trạng thái filter. Ghi ngày refresh, nguồn và người rà soát cạnh báo cáo.

### Thử nghiệm ý nghĩa nghiệp vụ

Tạo Pivot doanh thu theo vùng và tháng; xác nhận tổng từng hàng, từng cột và grand total đều bằng cùng tổng nguồn sau khi không lọc. Lọc một vùng và một tháng: sum phải bằng phép SUMIFS độc lập trên nguồn. Nếu có bảng dimension, so mã không khớp trước/sau relationship; các dòng orphan có thể rơi khỏi kết quả hoặc nằm trong blank tùy mô hình. Phân tích số đơn không nên đếm dòng fact nếu mỗi đơn có nhiều dòng; dùng số đơn duy nhất thích hợp, chẳng hạn distinct count trong Data Model nếu được hỗ trợ.

### Mẫu đối soát Pivot

| Thước đo | Kiểm tra độc lập | Khi lệch |
|---|---|---|
| Tổng doanh thu | SUM trên fact | Lọc, kiểu số, dòng thiếu/trùng |
| Số lượng | SUM số lượng | Đơn vị/hoàn trả |
| Số dòng | COUNTROWS hoặc đếm fact | Refresh, blank, khóa |
| Số đơn | Distinct mã đơn | Một đơn có nhiều dòng |

### Quản trị pivot

Đặt tên sheet và tiêu đề có thời điểm; không gõ tay vào ô kết quả pivot vì refresh sẽ ghi đè. Khi sao chép pivot, ghi rõ slicer nào áp dụng. Ẩn dữ liệu nhạy cảm không đồng nghĩa với bảo mật: file có thể chứa dữ liệu trong cache hoặc Data Model. Giới hạn quyền truy cập ở nơi lưu trữ và chia sẻ đúng nhóm. Với bảng lớn, cân nhắc Data Model hoặc BI theo dung lượng và nhu cầu đồng thời; Excel có giới hạn hàng và không phải kho dữ liệu doanh nghiệp.

## Bài tập thực hành

Tạo Pivot doanh thu theo KhuVuc và tháng; đặt slicer KhuVuc. So tổng khi không lọc với `SUM` nguồn, sau đó chọn CH-01, so với SUMIFS. Nêu vì sao đếm dòng FactDonHang không nhất thiết bằng số đơn.

## Đáp án và giải thích chi tiết

Grand total phải khớp tổng doanh thu fact sau khi kiểm tra mọi dòng nằm trong nguồn và Pivot đã refresh. Khi lọc CH-01, tính độc lập `SUMIFS` theo cùng điều kiện. Nếu Pivot dùng Data Model và dimension cửa hàng, kiểm tra khóa CH-01 tồn tại duy nhất trong dimension. Số đơn khác số dòng khi một đơn gồm nhiều mặt hàng; dùng distinct count trên mã đơn hoặc bảng đơn hàng cấp header. Nếu Pivot báo Count of DoanhThu, kiểm tra kiểu dữ liệu thực, đặc biệt giá trị có dấu phẩy, ký hiệu tiền và chuỗi rỗng. Lưu lựa chọn slicer trước khi chia sẻ để người đọc không diễn giải sai kỳ đang xem.

## Lỗi thường gặp và cách khắc phục

Quên Refresh làm dữ liệu mới không xuất hiện; nguồn chỉ lấy vùng cố định bỏ qua dòng cuối; đổi tên bảng hay cột có thể phá liên kết. Sum trên cột text thành Count; đổi định dạng hiển thị không chuyển text thành số. Group Date thất bại khi có ngày text hoặc ô trống. Average dòng bị hiểu nhầm là bình quân theo đơn; cần chọn đúng mẫu số. Trong Data Model, quan hệ nhiều-nhiều hoặc dimension không duy nhất có thể cho kết quả khó giải thích. Đếm đơn bằng đếm dòng làm phồng số. Slicer không điều khiển pivot khác nếu chưa kết nối cùng cache. Hãy ghi một phép đối chiếu độc lập và test từng slicer, không chỉ xem grand total.

## Checklist dùng ngay

- [ ] Grain của fact, khóa dòng và định nghĩa KPI được ghi rõ.
- [ ] Kiểu dữ liệu và khóa dimension được kiểm tra; không nhân bản khi join.
- [ ] Value Field Settings đúng phép tính và đơn vị; date là ngày thực.
- [ ] Refresh, slicer, filter và các pivot kết nối đã được thử.
- [ ] Grand total và lát cắt được đối chiếu bằng phép tính độc lập.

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
