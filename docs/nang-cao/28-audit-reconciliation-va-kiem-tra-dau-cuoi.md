# 28. Audit và reconciliation: thiết kế kiểm tra đầu-cuối cho workbook

## Mục tiêu học tập

Tạo dấu vết kiểm toán phù hợp trong Excel: đối chiếu nguồn với kết quả, kiểm tra khóa, tổng, số dòng, ngoại lệ và tách biệt người lập/người soát.

## Tình huống và giả định minh họa

Một SME bán lẻ giả định đối chiếu doanh thu đơn hàng từ hệ thống bán hàng với báo cáo nhập kế toán cuối tháng. Các số liệu minh họa để luyện thiết kế kiểm soát, không phải tư vấn kế toán hay quy định pháp lý.

## Lý thuyết và khung tư duy

Audit trong workbook ở đây là khả năng giải thích và kiểm tra cách số liệu đi từ nguồn tới đầu ra, không phải kết luận kiểm toán chuyên môn. Reconciliation (đối chiếu) là so sánh hai nguồn/điểm kiểm soát có định nghĩa tương đương, tìm và giải thích chênh lệch. “Hai tổng bằng nhau” chưa chứng minh mọi dòng đúng: một dòng thiếu và một dòng trùng cùng giá trị có thể bù nhau.

Thiết kế kiểm soát theo nhiều lớp: completeness (đầy đủ) — mọi dòng nguồn có mặt?; accuracy (đúng) — các trường được tính/biến đổi đúng?; validity (hợp lệ) — mã, ngày, số có nằm trong quy tắc?; uniqueness (duy nhất) — khóa giao dịch không trùng?; cutoff (đúng kỳ) — thời gian ghi nhận theo chính sách? Các khái niệm này giúp tạo test cụ thể thay vì chỉ xem màu hoặc grand total.

Đối chiếu cần cùng phạm vi, thời điểm, tiền tệ, trạng thái và đơn vị. Một báo cáo đã lọc đơn hủy không thể so với raw source còn cả đơn hủy mà không có điều chỉnh giải thích. Sử dụng bảng bridge giải thích chênh lệch có chủ đích (ví dụ đơn đang chờ xác nhận) và không ép chênh lệch về 0 bằng cách sửa công thức. Mỗi chênh lệch cần mã, số tiền, người xử lý, trạng thái và chứng cứ.

Tách biệt trách nhiệm (segregation of duties) quan trọng với workbook được dùng cho quyết định: người lập không nên tự phê duyệt mọi thay đổi quan trọng. Lưu phiên bản nguồn chỉ đọc, thời điểm trích xuất, tham số, phiên bản quy tắc và người chạy refresh. Version history trên hệ thống lưu trữ hữu ích nhưng không thay thế log rõ ràng về lần chạy. Không đưa dữ liệu nhạy cảm vào log nếu không cần thiết.

## Dữ liệu mẫu

| Kênh | Số dòng | Tổng giá trị giả định |
|---|---:|---:|
| Báo cáo nguồn POS | 1.250 | 486.500.000 |
| Bảng chuẩn hóa | 1.247 | 485.900.000 |
| Ngoại lệ có mã giải thích | 3 | 600.000 |

Mọi con số là giả định. Mục tiêu là chứng minh có 3 dòng và tổng 600.000 được giải thích, không khẳng định cách ghi nhận hay xử lý kế toán. Quy tắc đối chiếu thực tế cần được người phụ trách nghiệp vụ phê duyệt.

## Công thức hoặc thao tác trọng tâm

Kiểm tra mã dòng trùng: `=COUNTIF(DonHang[MaDong],[@MaDong])>1`. Kiểm tra mã hàng có trong danh mục: `=COUNTIF(DanhMuc[MaHang],[@MaHang])=0`. Tổng chênh lệch đơn giản `=TongNguon-TongDich`; số dòng lệch `=DongNguon-DongDich`. Dùng SUMIFS theo trạng thái/kỳ để so cùng phạm vi. Với thiết lập dùng `;`, ví dụ `=SUMIFS(DonHang[DoanhThu];DonHang[KhuVuc];"Miền Nam")`. Đừng dùng `IFERROR(...,0)` để biến phép chia hoặc tham chiếu lỗi thành số 0 mà không báo ngoại lệ.

### Xây bộ đối chiếu từ đầu-cuối

1. Định nghĩa câu hỏi: hai số liệu nào được so, kỳ nào, ai là chủ nguồn, thời điểm trích xuất, trạng thái nào bao gồm, tiền tệ và quy tắc làm tròn. Viết thành một câu có thể xác nhận, ví dụ “so tổng giao dịch hoàn tất theo ngày bán của POS trong tháng với bảng chuẩn hóa sau khi loại đúng trạng thái thử”. Không suy luận định nghĩa từ tên cột.
2. Đóng băng bản nguồn: lưu tệp hoặc snapshot chỉ đọc, ghi tên, đường dẫn, thời gian, số dòng và người tải. Tách source, working, result. Nếu nguồn được lấy qua Power Query, lưu trạng thái refresh/credential và file đầu vào. Không ghi đè nguồn để “sửa cho khớp”.
3. Tạo khóa đối chiếu. Mã đơn có thể có nhiều dòng; dùng mã dòng, hoặc ghép khóa theo quy tắc đã biết. Loại khoảng trắng/thay đổi kiểu dữ liệu có chủ đích nhưng giữ cột khóa gốc để tra ngược. Tạo danh sách trùng ở mỗi phía. Nếu khóa không duy nhất, xác định xử lý trước khi dò.
4. Kiểm tra completeness bằng số file, số dòng, phạm vi ngày đầu-cuối, tổng đơn, các mã có ở nguồn nhưng thiếu ở đích và ngược lại. Dùng COUNTIFS/XLOOKUP/Power Query Merge Anti Join. Không chỉ so tổng: thực hiện đối chiếu theo mã và trạng thái, lưu danh sách unmatched.
5. Kiểm tra accuracy bằng phép tính độc lập: nhân số lượng với đơn giá, tính lại thuế/chiết khấu theo định nghĩa đã được xác nhận, so tổng nhóm. Tách công thức sản xuất khỏi công thức kiểm tra để tránh cùng một lỗi logic làm hai kết quả cùng sai. Thử một vài mẫu tính tay.
6. Tạo sheet `Reconcile`: chỉ tiêu, nguồn A, nguồn B, chênh lệch, ngưỡng chấp nhận, giải thích, chủ sở hữu, bằng chứng, trạng thái, người rà soát. Ngưỡng không phải quyết định cá nhân: ghi căn cứ/quy định nội bộ và người phê duyệt. Trường hợp chưa giải quyết ghi “Open”, không thay bằng ghi chú mơ hồ.
7. Người thứ hai rà soát tổng, phạm vi lọc, dòng ngoại lệ, công thức và phiên bản nguồn. Ghi ngày/giờ kiểm, tên người lập, người kiểm. Lưu bản đã phê duyệt riêng với workbook làm việc. Sau sửa dữ liệu, chạy lại toàn bộ kiểm thử và cập nhật log.

### Bộ kiểm tra độc lập nhiều lớp

| Lớp | Kiểm tra | Mẫu kết quả |
|---|---|---|
| Đầy đủ | Số dòng, khóa thiếu/thừa | Unmatched list |
| Duy nhất | Khóa trùng hai phía | Duplicate report |
| Hợp lệ | Mã danh mục, ngày, kiểu số | Exception queue |
| Tính toán | SUM, giá trị dòng, tỷ lệ | Difference report |
| Kỳ | Ngày đầu-cuối, trạng thái | Cutoff review |

### Tạo bảng bridge chênh lệch

Bridge phải giải thích chênh lệch một lần, tránh nhập số điều chỉnh trực tiếp vào ô tổng. Mỗi dòng có mã tham chiếu, nhóm nguyên nhân, số tiền, người xử lý, ngày dự kiến, liên kết chứng cứ và trạng thái. Tổng bridge cộng với số liệu nguồn phải giải thích số đích; kiểm tra dấu cộng/trừ nhất quán. Không ghi nhận “làm tròn” khi chưa xác định thuật toán, đơn vị và mức ảnh hưởng. Nếu hai tổng khớp nhưng unmatched list còn dòng, chưa đóng reconciliation cho đến khi xác minh dòng đó.

### Bảng kiểm thử dữ liệu giả lập

Tạo bản sao thử và cố ý: thêm một dòng trùng, xóa một mã, đổi một ngày sang text, thay một số bằng chuỗi, làm đơn giá lệch 1. Mỗi lỗi phải kích hoạt ít nhất một kiểm tra. Nếu lỗi không bị phát hiện, bổ sung kiểm soát hoặc ghi rõ giới hạn. Chạy thêm trường hợp dữ liệu hợp lệ nhưng có zero, hoàn trả, hủy và giao dịch sát ranh giới tháng theo chính sách đã thống nhất.

### Hạn chế và bảo mật

Excel có thể lưu dữ liệu ẩn, cache Pivot, công thức và liên kết nguồn; xóa sheet hiển thị không xóa mọi bản sao. Khi chia sẻ báo cáo, tối thiểu hóa dữ liệu định danh, giới hạn quyền truy cập và dùng kho lưu trữ được tổ chức phê duyệt. Không coi mật khẩu sheet là biện pháp bảo mật mạnh. Kiểm tra nguồn liên kết bên ngoài trước khi gửi; người nhận không nhất thiết có quyền mở file nguồn.

## Bài tập thực hành

Với bảng POS và chuẩn hóa, dựng bảng reconciliation ba dòng kiểm soát: tổng số dòng, tổng giá trị, mã giao dịch trùng/mất. Giả lập bảng chuẩn hóa thiếu một giao dịch 200.000 và trùng một giao dịch 200.000 khác. Vì tổng vẫn có thể bằng, hãy mô tả kiểm tra phát hiện.

## Đáp án và giải thích chi tiết

So tổng không đủ phát hiện cặp sai số bù nhau. Dùng khóa dòng để lập danh sách anti-join: một mã xuất hiện ở POS không xuất hiện trong bảng chuẩn hóa, và một mã ngược lại; đồng thời dùng COUNTIF để phát hiện mã trùng. Số dòng có thể vẫn bằng do thiếu một và trùng một, tổng cũng có thể bằng khi giá trị bằng nhau, nên phải kiểm tra khóa duy nhất và tập hợp khóa. Dòng unmatched phải vào bảng ngoại lệ có nguyên nhân và chủ xử lý. Không tự sửa để khớp tổng; ghi rõ phạm vi, ngày, bộ lọc và nguồn trước khi người rà soát ký xác nhận.

## Lỗi thường gặp và cách khắc phục

So sánh báo cáo khác kỳ hoặc khác trạng thái; nhầm ngày tạo báo cáo với ngày giao dịch; bỏ qua hoàn trả; so số đã làm tròn với số chưa làm tròn; trùng khóa làm XLOOKUP lấy bản ghi đầu nhưng che nhiều bản ghi; dùng cùng công thức sai cho nguồn và đối chiếu; `IFERROR` che #N/A và trả 0; ghi điều chỉnh trực tiếp không có chứng cứ; xem tổng khớp là bằng chứng đầy đủ. Kiểm tra từng lỗi bằng case test, phân biệt lỗi dữ liệu với khác biệt định nghĩa. Bản log thiếu người rà soát hoặc phiên bản nguồn khiến kết quả không thể tái lập.

## Checklist dùng ngay

- [ ] Phạm vi, kỳ, trạng thái, đơn vị và nguồn hai phía đã định nghĩa.
- [ ] Lưu snapshot, thời điểm trích xuất, số dòng và phiên bản quy tắc.
- [ ] Kiểm tra số dòng, khóa duy nhất, unmatched, kiểu dữ liệu, tổng nhóm.
- [ ] Chênh lệch có bridge, bằng chứng, chủ xử lý, người duyệt.
- [ ] Chạy lỗi giả lập và lưu log kiểm tra; không chỉ dựa vào tổng khớp.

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
