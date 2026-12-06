# 31. Error-proofing, refresh và governance: workbook vận hành an toàn

## Mục tiêu học tập

Giảm lỗi thao tác bằng phân vùng input/formula/output, thông báo, bảo vệ hợp lý, quy trình refresh, quyền sở hữu, lịch sử thay đổi và bàn giao.

## Tình huống và giả định minh họa

Một SME dịch vụ giả định có workbook nhận đơn, làm sạch bằng Power Query, tổng hợp Pivot và dashboard gửi quản lý mỗi tuần. Nhân sự thay đổi, nguồn đôi khi đến muộn; mục tiêu là file dễ dùng và có thể khôi phục, không phải biến Excel thành hệ thống kiểm soát truy cập.

## Lý thuyết và khung tư duy

Error-proofing (poka-yoke) trong spreadsheet là thiết kế để giảm khả năng mắc lỗi và làm lỗi dễ phát hiện: ô đầu vào rõ ràng, validation, công thức nhất quán, báo trạng thái refresh, kiểm tra ngoại lệ và quy trình phục hồi. Không có workbook nào loại bỏ hoàn toàn lỗi. Mỗi biện pháp cần câu hỏi: lỗi nào cần ngăn, lỗi nào chỉ phát hiện, ai chịu trách nhiệm xử lý?

Governance xác định ai sở hữu workbook, ai được sửa logic, ai chạy refresh, ai duyệt kết quả, nguồn nào được phép và cách lưu phiên bản. Sheet Protect/Workbook Protect giúp tránh sửa nhầm nhưng không bảo mật mạnh; không dùng nó thay phân quyền nền tảng. Với dữ liệu nhạy cảm, quyền kiểm soát thuộc hệ thống lưu trữ, danh tính, chia sẻ và chính sách tổ chức.

Refresh là quy trình, không chỉ bấm nút. Trước refresh: nguồn có đủ file, đúng kỳ, đúng phiên bản? Sau refresh: query/pivot cập nhật, số dòng/tổng khớp, lỗi được xử lý? Nếu refresh thất bại, người dùng cần thấy rõ ngày dữ liệu cuối và trạng thái “chưa cập nhật”, không để số cũ giả dạng số mới. Credential không nên lưu hoặc chia sẻ trái quy định.

Workbook nên tách Input, Calculation/Queries, Output/Reports, Lists/Parameters và Documentation. Giữ công thức gốc tập trung, tô màu input nhưng kèm nhãn, khóa vùng công thức để chống ghi đè vô tình, và tạo hướng dẫn khôi phục. Nếu workbook quan trọng, duy trì nguồn chuẩn và bản sao theo chính sách, không phụ thuộc một người hoặc một bản duy nhất.

## Dữ liệu mẫu

| Vai trò | Việc cần làm | Không làm một mình |
|---|---|---|
| Nhập dữ liệu | Kiểm tra đủ file, tải nguồn | Sửa logic công thức |
| Chủ workbook | Quản lý định nghĩa, thay đổi | Tự phê duyệt mọi kỳ |
| Người rà soát | Kiểm tra tổng, ngoại lệ, ngày | Sửa trực tiếp nguồn gốc |
| Người nhận | Đọc kỳ/filter/trạng thái | Coi file là nguồn hệ thống |

Mô hình vai trò trên là gợi ý giả định cho bài tập; SME có thể gộp vai trò nhưng cần ghi rõ trách nhiệm và kiểm soát bù trừ khi một người làm nhiều công đoạn.

## Công thức hoặc thao tác trọng tâm

Cột trạng thái refresh có thể hiển thị ngày chạy query bằng cách ghi vào log khi hoàn tất, không dựa vào `NOW()` như dấu thời gian refresh vì nó thay đổi khi tính lại. Công thức kiểm tra bắt buộc có thể trả “OK”/“REVIEW” theo từng quy tắc, ví dụ `=IF(COUNTBLANK(DonHang[MaDon])=0,"OK","REVIEW")`; với locale dùng `;`, thay dấu phân cách đối số. IFERROR chỉ dùng khi lỗi được diễn giải rõ; không bọc mọi công thức để giấu #N/A, #VALUE! hoặc lỗi nguồn.

### Thiết kế workbook ít dễ hỏng

1. Tạo trang `BAT_DAU` ghi mục đích, chủ sở hữu, phiên bản, ngày cập nhật, nguồn được phép, kỳ dữ liệu và trình tự chạy. Nhắc người dùng tạo bản sao nếu thay đổi cấu trúc. Mục tiêu là người thay thế có thể thao tác mà không phải hỏi người tạo file.
2. Tách vùng nhập và công thức. Dùng Table cho giao dịch, Validation cho trường có danh mục, khóa công thức và tên cột rõ. Không dùng màu đơn lẻ để biểu thị nhập; thêm chữ “Nhập tại đây”. Hạn chế ô gộp trong vùng dữ liệu và tránh công thức hard-coded.
3. Tạo `Checks` hiển thị các chỉ số kiểm soát: file nguồn dự kiến/đã nhận, số dòng, ngày dữ liệu, khóa trùng, mã không khớp, tổng nguồn/đích và trạng thái. Mỗi check có ngưỡng được phê duyệt, người xử lý, liên kết ngoại lệ. “OK” chỉ khi mọi kiểm tra bắt buộc hoàn thành; không dùng một dấu tick chung để che lỗi chưa giải quyết.
4. Thiết kế refresh có hai pha. Trước: kiểm tra tên file, kỳ, số lượng, quyền và tính toàn vẹn. Sau: Refresh All, đợi hoàn tất, kiểm tra lỗi query, Pivot refresh, số dòng/tổng, ngày cập nhật và trạng thái filter. Nếu nguồn lỗi, giữ bản phát hành cũ nhưng gắn nhãn ngày cũ; không phát hành như dữ liệu hiện hành.
5. Dùng Protect Sheet để ngăn ghi đè công thức vô tình; cho phép chọn ô nhập, lọc/sắp xếp theo nhu cầu. Lưu mật khẩu theo quy trình tổ chức nếu dùng, không đặt mật khẩu trong cùng workbook. Bảo vệ sheet không chặn truy cập dữ liệu từ người có file; dùng quyền truy cập thư mục/hệ thống phù hợp.
6. Tạo log thay đổi: ngày, người, phiên bản, lý do, phạm vi, kiểm thử, người duyệt, kết quả. Thay công thức, schema, query, ngưỡng hoặc nguồn là thay đổi có tác động; thử trên bản sao. Giữ phiên bản phát hành đã duyệt riêng, định danh rõ `working` và `published`, tránh tên file `final_final2.xlsx`.
7. Viết hướng dẫn phục hồi: khi query không refresh, khi đường dẫn đổi, khi nhập nhầm, khi kết quả chênh. Nêu cách quay lại bản trước, liên hệ chủ sở hữu và cách lưu chứng cứ. Không hướng dẫn xóa lỗi nếu chưa phân loại.
8. Kiểm thử bàn giao với người không xây file: nhập một dòng, refresh, đọc trạng thái, xử lý một ngoại lệ, tìm định nghĩa KPI. Ghi chỗ người đó lúng túng và chỉnh giao diện/tài liệu. Rà soát định kỳ người sở hữu còn làm việc, quyền chia sẻ, đường dẫn nguồn và phiên bản Excel.

### Mẫu kiểm soát phát hành

| Mục | Tiêu chí | Trạng thái |
|---|---|---|
| Nguồn | Đủ file, đúng kỳ, không trùng tệp | Chờ xác nhận |
| Refresh | Query/Pivot hoàn tất, không lỗi | Chưa chạy |
| Đối chiếu | Dòng/tổng/ngoại lệ giải thích | Chưa soát |
| Phê duyệt | Người lập và người kiểm ghi nhận | Chưa duyệt |
| Phát hành | Ngày dữ liệu và người nhận rõ | Chưa phát hành |

### Hành vi xử lý sự cố

Nếu Refresh All báo lỗi, ghi lại thông báo đầy đủ, query nào lỗi, nguồn và thời điểm. Không nhấn refresh liên tục hoặc đổi credential theo phỏng đoán. Kiểm tra đường dẫn, tên file, quyền, schema, privacy levels theo hướng dẫn nội bộ. Nếu sự cố chưa giải quyết đúng giờ phát hành, thông báo dữ liệu cũ hoặc trì hoãn theo quy trình, không sửa số thủ công để “đủ báo cáo”.

Nếu công thức bị ghi đè, dừng chỉnh tiếp, xác định phạm vi ảnh hưởng, phục hồi từ version đã duyệt hoặc bản sao, rồi so sánh. Thay đổi logic phải qua test cases trước khi phát hành. Nếu file chứa dữ liệu cá nhân/bí mật, báo cáo sự cố qua kênh tổ chức được phê duyệt thay vì gửi bản trích xuất không kiểm soát.

### Ma trận rủi ro – kiểm soát

| Rủi ro | Ngăn ngừa | Phát hiện/phục hồi |
|---|---|---|
| File nguồn thiếu | Checklist nhận file | Đếm file, đối chiếu ngày |
| Công thức bị sửa | Protect, vùng input rõ | Check công thức, version history |
| Refresh lỗi | Hướng dẫn/owner | Trạng thái stale, log lỗi |
| Chia sẻ sai người | Quyền truy cập | Rà soát link/quyền định kỳ |

### Phân tầng giải pháp

Workbook dùng cá nhân có thể cần checklist và bản sao; workbook gửi báo cáo quản lý cần owner, log, đối soát, phê duyệt; workbook nhiều nhóm, dữ liệu nhạy cảm hoặc phải chạy thường xuyên nên đánh giá nền tảng có kiểm soát tốt hơn. Đừng tăng phức tạp nếu rủi ro thấp, nhưng cũng không dùng quy mô SME làm lý do bỏ kiểm soát.

## Bài tập thực hành

Viết SOP refresh 8 bước cho workbook mô tả, nêu người thực hiện, người kiểm và ba điều kiện không phát hành. Giả lập Power Query không tìm thấy một file; quyết định thông tin nào phải hiển thị trên dashboard.

## Đáp án và giải thích chi tiết

SOP: xác nhận kỳ và danh sách nguồn; lưu snapshot; kiểm tra số file và tên; mở workbook đúng phiên bản; Refresh All; kiểm tra lỗi query và ngày dữ liệu; kiểm tra dòng/tổng/mã ngoại lệ; người thứ hai đối chiếu và ký log; phát hành bản rõ kỳ/phiên bản. Không phát hành như dữ liệu mới nếu thiếu nguồn bắt buộc, có chênh lệch chưa giải thích, hoặc chưa có người rà soát. Khi thiếu file, dashboard hiển thị “Refresh chưa hoàn tất—dữ liệu đến ngày …”, không giữ số cũ không nhãn. Ghi file thiếu, chủ nhận bổ sung và thời điểm lỗi; không tạo bản ghi tổng giả để bù.

## Lỗi thường gặp và cách khắc phục

Protect Sheet bị hiểu nhầm là mã hóa/bảo mật; workbook dùng mật khẩu yếu; refresh timestamp lấy NOW() nên đổi khi mở; dữ liệu cache còn dù sheet ẩn; log không có ai kiểm; mọi người dùng bản riêng; lỗi bị IFERROR đổi thành 0; công thức bị sửa nhưng không phát hiện; nhân viên dùng refresh cũ; quyền link chia sẻ không được rà soát. Khắc phục bằng thiết kế phân vai, log, status stale, check công thức, versioning và quyền nền tảng, không chỉ thêm mật khẩu hoặc màu sắc.

## Checklist dùng ngay

- [ ] Có owner, backup, người chạy, reviewer, người nhận và quy tắc thay đổi.
- [ ] Input/formula/output tách; có hướng dẫn, check sheet và status refresh.
- [ ] Điều kiện dừng phát hành và xử lý stale được ghi.
- [ ] Version/log và bản phục hồi có thể truy lại; không che lỗi bằng IFERROR.
- [ ] Quyền chia sẻ/nơi lưu phù hợp độ nhạy; Protect không bị xem là bảo mật.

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
