# 30. Dashboard Excel cho SME: KPI, bố cục, tương tác và thông điệp

## Mục tiêu học tập

Thiết kế dashboard trả lời câu hỏi quản lý rõ ràng: chọn KPI có định nghĩa, bố cục ưu tiên, biểu đồ phù hợp, bộ lọc minh bạch và kiểm thử khả năng đọc.

## Tình huống và giả định minh họa

Một doanh nghiệp dịch vụ giả định muốn theo dõi số yêu cầu, tỷ lệ hoàn thành đúng hẹn, thời gian xử lý và lượng tồn theo tuần. Dữ liệu và ngưỡng ví dụ chỉ để thực hành, không phải mục tiêu/chuẩn hiệu suất ngành.

## Lý thuyết và khung tư duy

Dashboard tốt không phải một trang đầy biểu đồ; đó là giao diện giúp người đọc hiểu trạng thái và quyết định bước tiếp theo. Trước khi vẽ, xác định người xem, quyết định cần hỗ trợ, thời hạn dữ liệu và câu hỏi chính. Nếu câu hỏi là “khối lượng thay đổi theo tuần?”, đường biểu diễn thời gian phù hợp; nếu là “tỷ trọng theo trạng thái?”, thanh ngang hoặc bảng tổng hợp có thể rõ hơn; nếu là “đang lệch mục tiêu bao nhiêu?”, KPI kèm biến động và định nghĩa mới hữu ích.

KPI cần tên, công thức, tử số/mẫu số, phạm vi, kỳ, đơn vị, nguồn, quy tắc loại trừ và chủ sở hữu. Tỷ lệ đúng hẹn là số yêu cầu hoàn thành đúng hạn chia số yêu cầu đủ điều kiện theo định nghĩa. Không cộng tỷ lệ tuần để ra tỷ lệ tháng; cộng numerator và denominator rồi tính lại. Số liệu cần ngày chốt và dấu hiệu stale nếu refresh thất bại.

Thiết kế thị giác nên dùng phân cấp: vài KPI quan trọng ở đầu, xu hướng ở giữa, bảng chi tiết/ngoại lệ ở cuối. Màu có ngữ nghĩa nhất quán, nhưng không dùng màu đơn độc để mã hóa trạng thái; thêm nhãn hoặc ký hiệu. Tránh 3D, trục cắt gây phóng đại, quá nhiều màu và nhãn số dày. Giữ đơn vị rõ: “triệu đồng”, “%”, “yêu cầu”, và làm rõ giá trị thực so với mục tiêu.

Excel dashboard có thể lấy từ PivotTable, Table, công thức động, biểu đồ và slicer. Slicer lọc nhưng có thể tạo trạng thái ẩn; tiêu đề phải nêu filter đang áp dụng. Một hình ảnh tĩnh in ra cần hiển thị thời điểm cập nhật và bộ lọc. Dashboard không thay thế phân tích nguyên nhân; tương quan không chứng minh nguyên nhân. Mỗi biểu đồ nên có câu hỏi, dấu hiệu đáng chú ý và giới hạn giải thích.

## Dữ liệu mẫu

| Tuần | Yêu cầu nhận | Hoàn thành đúng hạn | Tồn cuối tuần | Giờ xử lý |
|---|---:|---:|---:|---:|
| W22 | 120 | 102 | 34 | 315 |
| W23 | 136 | 119 | 38 | 352 |
| W24 | 128 | 115 | 31 | 341 |

Các số là giả định. Tỷ lệ đúng hẹn đơn giản theo bảng là hoàn thành đúng hạn chia yêu cầu nhận, nhưng trong thực tế có thể cần loại các yêu cầu chưa tới hạn, hủy hoặc mở; định nghĩa phải được chủ quy trình xác nhận trước khi hiển thị KPI.

## Công thức hoặc thao tác trọng tâm

Tỷ lệ minh họa `=IFERROR([@[Hoàn thành đúng hạn]]/[@[Yêu cầu nhận]],0)` nhưng IFERROR có thể che lỗi dữ liệu; tốt hơn hiển thị `N/A` nếu mẫu số 0 và có cảnh báo kiểm tra. Tổng tỷ lệ kỳ không phải trung bình các tỷ lệ tuần: `=SUM(Tbl[Hoàn thành đúng hạn])/SUM(Tbl[Yêu cầu nhận])`. Với thiết lập dùng dấu chấm phẩy, hàm IFERROR dùng `=IFERROR(công_thức;"N/A")`. Đặt tên ô mục tiêu như `MucTieuDungHan`; ghi đơn vị và chủ sở hữu, không chôn ngưỡng trong công thức.

### Quy trình thiết kế dashboard

1. Viết một câu mục tiêu: “Trưởng vận hành cần nhận ra trong 30 giây liệu backlog và đúng hẹn đang cải thiện hay xấu đi, theo vùng và tuần”. Nếu không có quyết định cụ thể, chưa cần thêm biểu đồ. Xác định người đọc chính, thiết bị (màn hình hay in), tần suất và phạm vi quyền truy cập.
2. Lập data dictionary cho KPI: tử số, mẫu số, thời điểm, trạng thái bao gồm, đơn vị và nguồn. Chốt định nghĩa trước khi làm biểu đồ. Ví dụ, “tồn” là yêu cầu chưa hoàn thành tại thời điểm cuối tuần, không phải lượng việc nhận trong tuần; hai khái niệm không thể thay nhau.
3. Chuẩn hóa nguồn bằng Table/Power Query; giữ dữ liệu chi tiết, không nhập tổng KPI bằng tay trên dashboard. Tạo sheet tính toán riêng hoặc Pivot/measure đã kiểm thử. So tổng với nguồn và thử một kỳ mẫu bằng tính tay. Không thêm dữ liệu giả lập vào báo cáo thật mà không gắn nhãn.
4. Phác bố cục: tiêu đề với kỳ và thời điểm cập nhật; hàng KPI; xu hướng chính; so sánh theo nhóm; bảng ngoại lệ hoặc ghi chú. Hạn chế số KPI đầu trang khoảng 3–5 theo nhu cầu, không phải quy tắc cứng. Mỗi biểu đồ phải trả lời một câu hỏi riêng, nhãn trục và đơn vị rõ.
5. Chọn chart: đường cho xu hướng liên tục; thanh ngang cho xếp hạng danh mục; cột cho so sánh ít kỳ; bảng khi giá trị chính xác quan trọng. Không dùng biểu đồ tròn cho nhiều nhóm khó so sánh. Thêm mục tiêu bằng đường tham chiếu nếu có thẩm quyền và giải thích; không tự đặt mục tiêu.
6. Thêm slicer nếu người dùng cần lọc vùng/kênh, kết nối đúng PivotTable, kiểm tra mặc định và tiêu đề lọc. Dành chỗ cho chỉ báo “Tất cả” hoặc trạng thái đã chọn. Nếu biểu đồ dùng dữ liệu công thức khác pivot, xác nhận slicer có điều khiển nó không; không tạo giao diện giả tương tác.
7. Kiểm thử dashboard ở kích thước màn hình và bản in. Kiểm tra màu tương phản, cỡ chữ, độ dài nhãn, số âm, không có dữ liệu, refresh lỗi, filter một vùng, filter không có dòng. Dùng người chưa tham gia xây dựng đọc thử và hỏi họ hiểu thông điệp gì, tránh chỉ hỏi “có đẹp không?”.
8. Thêm thông tin vận hành: người sở hữu, ngày cập nhật cuối, nguồn, cách báo sự cố, định nghĩa KPI liên kết. Tạo trạng thái stale khi ngày refresh vượt lịch; không để số cũ trông như hiện tại. Lưu snapshot đã duyệt nếu cần tái lập lịch sử.

### Bố cục mẫu một trang

| Vị trí | Nội dung | Câu hỏi |
|---|---|---|
| Đầu trang | Kỳ, ngày refresh, filter | Dữ liệu nào đang xem? |
| Thẻ KPI | Yêu cầu, đúng hẹn, tồn | Hiện trạng ra sao? |
| Biểu đồ xu hướng | 8 tuần | Đang đổi chiều không? |
| Thanh theo vùng | Backlog từng vùng | Nơi nào cần kiểm tra? |
| Bảng ngoại lệ | Mã, ngày, trạng thái | Bắt đầu xử lý ở đâu? |

### Diễn giải KPI đúng cách

Ví dụ tuần W22 có 102/120 = 85%, W23 là 119/136 ≈ 87,5%, W24 là 115/128 ≈ 89,8%. Tỷ lệ tháng giả lập phải tính từ tổng tử số 336 chia tổng mẫu số 384, xấp xỉ 87,5%, không cộng tỷ lệ và không nhất thiết lấy trung bình đơn giản nếu mẫu số các tuần khác nhau. Chênh lệch tỷ lệ giữa tuần cuối và đầu khoảng 4,8 điểm phần trăm, không phải tăng 4,8 phần trăm tương đối. Cần gọi đúng đơn vị.

Một biểu đồ tăng tỷ lệ đúng hẹn không chứng minh chất lượng dịch vụ tổng thể tăng; có thể thay đổi cách phân loại hoặc lượng việc. Kết hợp định nghĩa, volume, tồn và thời gian xử lý, rồi điều tra nguyên nhân bằng dữ liệu chi tiết. Tránh nhãn “tốt/xấu” khi mục tiêu chưa được phê duyệt. Hiển thị cả cảnh báo dữ liệu bất thường và không có thông tin thay vì tự tô xanh.

### Kiểm tra chất lượng trình bày

Bỏ bớt chi tiết trang trí, tạo khoảng trống để mắt định hướng. Dùng một font thống nhất, định dạng số thống nhất và phần trăm có số lẻ vừa đủ. Không cắt trục y để làm biến động nhỏ trông lớn; nếu dùng trục không bắt đầu từ 0 cho đường xu hướng, giải thích và giữ thang phù hợp. Đảm bảo người xem in trắng đen vẫn phân biệt được nhóm bằng nhãn hoặc kiểu nét.

### An toàn dữ liệu khi chia sẻ

Dashboard tổng hợp có thể vẫn làm lộ thông tin nhạy cảm qua drill-down, cache hoặc sheet ẩn. Ẩn tab không phải kiểm soát truy cập. Tạo bản phát hành chỉ chứa dữ liệu cần thiết, xóa liên kết ngoài không dùng theo quy trình, và phân quyền nơi lưu. Đánh dấu rõ bản demo chứa dữ liệu minh họa.

## Bài tập thực hành

Tính tỷ lệ đúng hạn mỗi tuần và cả ba tuần, vẽ đường theo tuần và thanh backlog theo vùng (có thể bổ sung dữ liệu giả định). Thêm tiêu đề cho biết kỳ và thời điểm refresh. Nêu cách xử lý khi một tuần không có yêu cầu nhận.

## Đáp án và giải thích chi tiết

W22 85%; W23 khoảng 87,5%; W24 khoảng 89,84%. Tỷ lệ gộp là 336/384 = 87,5%, khác với trung bình không trọng số của các tỷ lệ tuần. Nếu tuần không có yêu cầu, mẫu số bằng 0 nên hiển thị N/A hoặc “Không có dữ liệu”, không hiển thị 0% vì 0% mang nghĩa có yêu cầu nhưng không hoàn thành đúng hạn. Dashboard ghi “Dữ liệu giả định đến hết W24; refresh ngày …” và slicer đang áp dụng. Bar backlog cần có nguồn tồn cuối tuần được tính theo một định nghĩa nhất quán; không lấy yêu cầu nhận trừ hoàn thành mà bỏ qua tồn đầu kỳ.

## Lỗi thường gặp và cách khắc phục

Định nghĩa KPI đổi giữa các tháng mà không ghi phiên bản; lấy trung bình tỷ lệ có trọng số sai; biểu đồ dùng nguồn khác phạm vi với thẻ KPI; slicer lọc chart này nhưng không lọc chart kia; màu đỏ/xanh không có giải thích; trục/đơn vị thiếu; ngày refresh cũ; 0 bị hiểu là thiếu dữ liệu; hàng đợi tồn không nhất quán với số nhận trừ số hoàn thành; nhãn quá nhỏ khi in. Kiểm tra số liệu gốc, tỷ lệ tổng, bộ lọc, trạng thái rỗng, stale và bản in trước khi phát hành.

## Checklist dùng ngay

- [ ] Người xem, câu hỏi và quyết định được xác định.
- [ ] Từng KPI có công thức, tử/mẫu, phạm vi, đơn vị, nguồn, chủ sở hữu.
- [ ] Tổng tỷ lệ tính từ tổng tử/mẫu; không có mẫu số xử lý rõ.
- [ ] Biểu đồ, filter, ngày refresh và trạng thái không dữ liệu được thử.
- [ ] Bản chia sẻ tối thiểu hóa dữ liệu; nhãn, tương phản, in đọc được.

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
