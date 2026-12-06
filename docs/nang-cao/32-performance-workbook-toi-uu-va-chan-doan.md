# 32. Tối ưu hiệu năng workbook: đo, thu gọn và giữ kết quả đúng

## Mục tiêu học tập

Chẩn đoán workbook chậm theo nguyên nhân, tối ưu phạm vi/công thức/Pivot/Power Query hợp lý và bảo toàn tính đúng đắn trong quá trình cải thiện.

## Tình huống và giả định minh họa

Một workbook SME giả định chứa 80.000 giao dịch, nhiều cột công thức, 12 PivotTable, định dạng áp dụng tới hàng triệu ô và query đọc lại cả thư mục. Mục tiêu là giảm thời gian mở/tính/refresh mà không bỏ sót giao dịch.

## Lý thuyết và khung tư duy

Hiệu năng Excel là nhiều triệu chứng khác nhau: mở file lâu, nhập liệu trễ, tính lại lâu, refresh query chậm, Pivot phản hồi chậm, tệp lớn hoặc lỗi bộ nhớ. Cần đo từng triệu chứng, xác định thao tác tạo chậm và so sánh trên bản sao; không xóa công thức ngẫu nhiên. Workbook chậm đôi khi do nguồn mạng, phần bổ trợ, máy tính hoặc công thức volatile chứ không phải bản thân dung lượng hàng.

Nguyên nhân thường gặp: công thức mảng lớn và lặp lại, tham chiếu toàn cột ở hàng nghìn công thức, NOW/TODAY/INDIRECT/OFFSET volatile, conditional formatting mở rộng toàn sheet, nhiều kiểu định dạng lẻ, PivotCache trùng, nhiều query tải dư ra sheet, hình ảnh không nén, external links hoặc công thức phụ thuộc chuỗi dài. Tối ưu bằng cách đo, khoanh vùng, thử thay đổi một lần và kiểm thử lại.

Excel Table giúp giới hạn dữ liệu và tham chiếu theo cấu trúc; không phải lúc nào cũng nhanh hơn mọi cách. Power Query có thể làm sạch thay vì hàng chục cột công thức lặp. PivotTable/Data Model có thể tổng hợp gọn nhưng vẫn phải tính toán và refresh. Không chọn công cụ chỉ dựa trên tốc độ: cần xét khả năng bảo trì, tương thích, quyền truy cập và độ chính xác.

Chế độ Calculation Manual có thể làm nhập nhanh tạm thời, nhưng dễ khiến kết quả cũ. Nếu dùng, quy trình phải biết lúc nào Calculate Now/Full Recalc, trạng thái calculation mode được kiểm tra trước phát hành và workbook được mở lại để xác nhận. Không dùng Manual như giải pháp lâu dài để che công thức kém hiệu quả.

## Dữ liệu mẫu

| Triệu chứng | Kiểm tra đầu tiên | Biện pháp thử |
|---|---|---|
| Tính lại chậm | Calculation mode, volatile formulas | Tách phép tính lặp |
| Refresh lâu | Nguồn, query steps, file thừa | Lọc sớm, chỉ tải output |
| Tệp lớn | Used Range, ảnh, cache, format | Thu gọn bản sao |
| Pivot phản hồi chậm | Cache và model | Giảm pivot dư, kiểm tra nguồn |

Ví dụ 80.000 dòng và số Pivot trên chỉ là giả định. Không dùng chúng làm ngưỡng cứng; tốc độ phụ thuộc cấu hình máy, Excel, mạng, công thức và dữ liệu thực tế.

## Công thức hoặc thao tác trọng tâm

Thay `=SUM(A:A)` lặp trong hàng nghìn công thức bằng vùng Table có kiểm soát như `=SUM(DonHang[DoanhThu])` hoặc một kết quả tổng tính một lần dùng lại. Nếu `TODAY()` lặp trong nhiều công thức, đặt ngày tham chiếu một ô có kiểm soát, ghi thời điểm và dùng nhất quán. Tránh thay bằng hằng số ngày không có log. Đối với SUMIFS, giới hạn vùng cùng kích thước; `=SUMIFS(DonHang[DoanhThu],DonHang[KhuVuc],A2)` và ở locale dấu chấm phẩy dùng `;`. Đo thời gian trước/sau trên cùng workbook và máy.

### Quy trình chẩn đoán an toàn

1. Lưu bản phát hành gốc chỉ đọc và tạo bản sao thử. Ghi kích thước, thời gian mở, tính lại, refresh, thời gian lưu, thao tác gây treo, phiên bản Excel, máy và đường dẫn mạng. Chọn một tác vụ kiểm chuẩn có kết quả đã biết. Không đổi nhiều thứ cùng lúc.
2. Kiểm tra Calculation Options, workbook calculation mode, liên kết ngoài, add-ins và kết nối mạng. Xác nhận file có thực sự tính lại hay đang dùng kết quả cache cũ. Ghi nhận khi máy chạy local so với mạng nếu chính sách cho phép; không chuyển dữ liệu nhạy cảm ra ngoài để test.
3. Xem Name Manager, Find formulas, Formulas → Error Checking, Conditional Formatting Rules Manager, Queries & Connections, Pivot caches và Used Range. Tìm whole-column formulas lặp, volatile functions, công thức mảng lớn, định dạng cả cột, ảnh dung lượng cao, style dư, liên kết tới file cũ. Ghi ứng viên, không xóa ngay.
4. Thu hẹp nguồn: dùng Table có dữ liệu thực, lọc cột/hàng không dùng sớm trong Power Query, chỉ load bảng cuối, xóa query connection-only dư khi đã xác nhận. Tránh query tự đọc output, duplicate files hoặc nạp toàn bộ thư mục không lọc. Giữ cột nguồn cần kiểm toán.
5. Tối ưu công thức: tính kết quả lặp một lần, dùng helper columns rõ ràng khi giúp tránh lặp logic nặng, tránh công thức volatile không cần, tránh tham chiếu toàn cột trong thao tác mảng lớn. Mảng động nên giới hạn đúng Table, không xử lý 1 triệu dòng nếu chỉ có 20.000. Giảm công thức lồng quá sâu, nhưng không biến thành một công thức khó đọc chỉ để rút ngắn.
6. Rà soát conditional formatting: vùng áp dụng có giới hạn, rules không trùng, công thức tham chiếu chính xác. Xóa định dạng thừa trong bản sao, chỉ sau khi kiểm tra Used Range và ảnh hưởng. Thu gọn ảnh, pivot cache hoặc sheet ẩn dư khi đã xác nhận không còn phụ thuộc; tránh xóa cache lịch sử mà người dùng cần.
7. Tạo baseline kết quả: tổng doanh thu, số dòng, số khóa, KPI, một vài lát cắt và danh sách ngoại lệ. Sau mỗi thay đổi, chạy cùng bài test, so sánh kết quả và thời gian. Tối ưu bị từ chối nếu nhanh hơn nhưng thay đổi số liệu không giải thích được.
8. Nếu bắt buộc dùng Manual Calculation, thêm checklist trước phát hành: Calculate Full, chờ hoàn tất, so trạng thái, lưu, đóng/mở và xác nhận lại. Thông báo rõ workbook có chế độ Manual. Với workbook chia sẻ nhiều người, ưu tiên Automatic hoặc kiến trúc khác thay vì phụ thuộc hành vi người dùng.
9. Ghi lại thay đổi, thời gian trước/sau, công thức bị ảnh hưởng và chủ duyệt. Nếu không cải thiện đáng kể, rollback. Nếu quy mô vượt phù hợp, cân nhắc database, Power BI hoặc ứng dụng nguồn theo quy trình tổ chức, thay vì tiếp tục thêm công thức.

### Thử nghiệm từng lớp

**Calculation:** tạm đánh giá từng sheet, lấy một mẫu formula, dùng Evaluate Formula/Trace Precedents để phát hiện phụ thuộc. **Refresh:** đo từng query, xem nguồn có truy cập mạng chậm, bước sort/group không cần thiết hoặc file thừa. **Pivot:** kiểm tra mọi pivot còn dùng, nguồn Table, filter và cache. **File:** so sánh dung lượng, định dạng mở rộng, ảnh và object; mở lại để xem workbook còn ổn. Bài test cùng một máy và phiên bản giúp phép đo trước/sau có ý nghĩa.

### Bảng quyết định tối ưu

| Cách làm | Khi hữu ích | Rủi ro cần test |
|---|---|---|
| Table thay range cố định | Dữ liệu thêm dòng | Công thức structured reference |
| Power Query chuẩn hóa | Quy trình nhập lặp | Locale, dòng lỗi, refresh |
| Tính trung gian một lần | Logic lặp nhiều lần | Công thức helper đúng |
| Manual Calculation | Tính thử tương tác nặng | Kết quả stale |
| Giảm định dạng dư | Used Range phình | Format nghiệp vụ mất |

### Kỷ luật đo đạc

Không kết luận “đã nhanh hơn” dựa trên cảm giác một lần; refresh cache, mạng, antivirus và tác vụ nền làm thời gian biến động. Đo vài lần theo cùng kịch bản, ghi median hoặc khoảng thời gian, ghi khác biệt môi trường. Chấp nhận cải thiện nếu có tác động người dùng và không làm tăng chi phí bảo trì quá mức. Không tối ưu vi mô công thức vài ms khi nguyên nhân chính là tệp nguồn lớn tải qua mạng.

### Khi workbook đã vượt giới hạn phù hợp

Dấu hiệu gồm nhiều người sửa đồng thời, nhu cầu phân quyền từng dòng, lịch sử giao dịch lớn, refresh phụ thuộc một máy, báo cáo phải chạy liên tục hoặc cần audit nhiều năm. Có thể giữ Excel làm công cụ phân tích phía người dùng nhưng chuyển nguồn chuẩn, lịch chạy, quyền và log sang nền tảng có quản lý. Lộ trình cần đánh giá bởi người sở hữu hệ thống và dữ liệu; không di chuyển dữ liệu thật khi chưa có phân quyền, sao lưu và kế hoạch phục hồi.

## Bài tập thực hành

Chọn một workbook thử có ít nhất 1.000 dòng. Ghi thời gian mở/tính/refresh và kích thước. Tìm một công thức lặp toàn cột, một query nạp dư hoặc vùng định dạng lớn; sửa một nguyên nhân, chạy lại các test tổng và 5 mẫu chi tiết. Viết kết quả trước/sau.

## Đáp án và giải thích chi tiết

Kết quả tốt không chỉ là thời gian giảm; tổng, số dòng, ngoại lệ và mẫu chi tiết phải giữ nguyên hoặc có khác biệt giải thích được. Nếu thay whole-column SUMIFS bằng Table reference, kiểm tra Table chứa cả dòng cuối, tính đúng sau khi thêm dòng. Nếu lọc query sớm, xác nhận không lọc mất kỳ/loại giao dịch hợp lệ. Nếu xóa định dạng thừa, kiểm tra vùng nhập và báo cáo. So thời gian trên cùng máy, đóng workbook giữa các lượt khi cần và ghi biến động. Nếu calculation mode chuyển Manual, phải Calculate Full trước đối chiếu; kết quả cache có thể khiến test nhìn như đạt nhưng chưa tính.

## Lỗi thường gặp và cách khắc phục

Đo trên máy khác nhau; xóa cột/sheet chưa hiểu; thu hẹp range làm mất dòng mới; dùng Manual rồi phát hành số cũ; gộp công thức làm mất khả năng audit; loại bỏ kiểm tra để tiết kiệm thời gian; xóa PivotCache nhưng không test; tin rằng file nhỏ hơn đồng nghĩa nhanh hơn; tối ưu do phỏng đoán mà không benchmark. Luôn giữ snapshot, thay một biến, chạy test hồi quy và có rollback. Đảm bảo các kết quả đúng với nguồn và định nghĩa trước khi phát hành.

## Checklist dùng ngay

- [ ] Có baseline thời gian, máy/phiên bản, kích thước và tác vụ gây chậm.
- [ ] Dùng bản sao; xác định nguyên nhân theo calculation/query/pivot/file.
- [ ] Thay đổi từng lần, ghi lý do và bảo toàn kiểm soát.
- [ ] Chạy test hồi quy số dòng, tổng, khóa, ngoại lệ, mẫu chi tiết.
- [ ] Manual Calculation nếu có được kiểm soát; lưu cách rollback và owner.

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
