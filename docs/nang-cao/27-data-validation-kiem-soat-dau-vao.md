# 27. Data Validation nâng cao: kiểm soát đầu vào và phát hiện ngoại lệ

## Mục tiêu học tập

Tạo danh sách phụ thuộc, ràng buộc ngày/số, thông báo nhập liệu và báo cáo ngoại lệ; hiểu giới hạn của Data Validation khi dữ liệu được dán hoặc nhập từ hệ thống khác.

## Tình huống và giả định minh họa

Một công ty dịch vụ bảo trì giả định ghi nhận yêu cầu khách hàng với khu vực, loại dịch vụ, ngày hẹn, số giờ và trạng thái. Mục tiêu là giảm lỗi nhập nhưng vẫn có bước rà soát vì Excel không thể bảo đảm mọi dữ liệu đều hợp lệ.

## Lý thuyết và khung tư duy

Data Validation là rào kiểm soát tại ô: List, Whole number, Decimal, Date, Time, Text length hoặc Custom. Nó có thể hiển thị danh sách, giới hạn giá trị và thông báo lỗi. Quy tắc không phải là bảo mật hay kiểm chứng nghiệp vụ tuyệt đối; người dùng có thể dán dữ liệu, copy từ workbook khác hoặc một số công cụ nhập có thể bỏ qua/copy quy tắc. Vì vậy cần cả quy tắc đầu vào và kiểm tra hậu nhập.

Validation List nên dựa trên danh mục được quản lý, không gõ chuỗi dài phân cách dấu phẩy trong cửa sổ Source. Một dải tên hoặc tham chiếu Table/named range dễ duy trì hơn; Data Validation có giới hạn cú pháp và hành vi khác nhau giữa các phiên bản. Danh sách phụ thuộc (ví dụ dịch vụ theo nhóm) có thể thực hiện bằng named range và INDIRECT, nhưng tên có khoảng trắng, danh mục động và bảo trì nhiều nhóm làm tăng phức tạp. Bản Excel mới có thể cho phép spill reference, song cần test trên môi trường dùng thật.

Custom Validation dùng công thức trả TRUE khi hợp lệ. Với ngày kết thúc không sớm hơn ngày bắt đầu, công thức có thể so ô hiện tại với ô tương ứng. Khi áp dụng cho nhiều dòng, phải xác định ô đầu tiên và địa chỉ tương đối/tuyệt đối chính xác. Data Validation chỉ ngăn lỗi khi người dùng nhập qua giao diện có áp dụng quy tắc; không thay thế kiểm tra dữ liệu nguồn, quyền duyệt hay hồ sơ nghiệp vụ.

Thông báo Input Message hướng dẫn ở điểm nhập; Error Alert Stop chặn nhập trực tiếp không hợp lệ; Warning/Information cho phép bỏ qua. Chọn mức nghiêm theo tác động và quy trình sửa, không bật cảnh báo chung chung cho mọi thứ. Dòng ngoại lệ nên được báo bằng công thức kiểm tra, conditional formatting hoặc query riêng; tránh tô màu mà không cho biết nguyên nhân.

## Dữ liệu mẫu

| MaYC | KhuVuc | LoaiDichVu | NgayHen | SoGio | TrangThai |
|---|---|---|---|---:|---|
| YC-110 | Miền Bắc | Bảo trì | 15/06/2026 | 2 | Mới |
| YC-111 | Miền Nam | Lắp đặt | 16/06/2026 | 3.5 | Đang xử lý |
| YC-112 | Miền Trung | Kiểm tra | 18/06/2026 | 1 | Hoàn tất |

Dữ liệu hoàn toàn giả định. Danh mục để trên sheet `DanhMuc`: khu vực, loại dịch vụ và trạng thái. Cần thống nhất nếu cột giờ chấp nhận nửa giờ, nếu ngày hẹn phải là ngày làm việc và ai được quyền đổi trạng thái cuối.

## Công thức hoặc thao tác trọng tâm

Đặt Data Validation Custom cho ô E2 (giả sử E là SốGio): `=AND(ISNUMBER(E2),E2>0,E2<=24)`; phiên bản dấu chấm phẩy: `=AND(ISNUMBER(E2);E2>0;E2<=24)`. Nếu bắt buộc tăng theo nửa giờ, thêm `=MOD(E2*2,1)=0` ghép với AND. Với ngày hẹn từ hôm nay trở đi: `=AND(ISNUMBER(D2),D2>=TODAY())`. Khi áp dụng cả dải, để tham chiếu dòng tương đối (`E2`, `D2`), không khóa số dòng. Kiểm tra quy tắc bằng nhập giá trị hợp lệ, không hợp lệ và paste nhiều dòng.

### Thiết lập có chủ đích

1. Tạo bảng danh mục có mã ổn định, tên hiển thị và cờ đang hoạt động. Không xóa mã cũ đã dùng; chuyển sang inactive để lịch sử không mất ngữ nghĩa. Tạo named range hoặc nguồn dạng Table, xác nhận vùng có đúng các mục hiện hành. Dữ liệu danh mục chỉ do vai trò được phép sửa.
2. Chuyển dữ liệu đầu vào thành Table, ghi rõ loại dữ liệu và đơn vị trong tiêu đề/ghi chú. Chọn cột KhuVuc, mở Data → Data Validation → List, đặt Source từ vùng/named range, bật dropdown và Error Alert Stop. Nhập Input Message ngắn cho biết cách chọn và người liên hệ khi thiếu lựa chọn.
3. Tạo validation cho ngày, số lượng hoặc độ dài mã. Mỗi quy tắc phản ánh yêu cầu đã được xác nhận: ngày trong khoảng nào, giờ có thể bằng 0 hay không, có chấp nhận nửa đơn vị không. Không tự quyết một ngưỡng rủi ro cho doanh nghiệp; ghi giả định, xin chủ sở hữu quy trình xác nhận rồi mới triển khai.
4. Tạo Custom formula bằng địa chỉ ô đầu tiên của phạm vi được chọn; chỉ khóa cột/hàng khi cần. Với khoảng ngày từ B2 đến C2, kiểm tra `=AND(ISNUMBER(B2),ISNUMBER(C2),C2>=B2)`. Xem lại Formula Separator theo Excel đang cài và thử áp dụng cho dòng thứ hai, thứ ba để bắt lỗi tham chiếu tuyệt đối sai.
5. Chọn Error Alert Stop nếu quy tắc bắt buộc; Warning nếu người dùng có quyền ngoại lệ và cần giải thích; Information nếu chỉ nhắc. Thông báo nêu lỗi, cách sửa và chủ sở hữu; “Sai dữ liệu” không giúp người nhập biết phải làm gì. Nhắc rằng dán từ nguồn ngoài có thể bỏ qua quy tắc.
6. Tạo cột kiểm tra hậu nhập `KiemTra` hoặc query ngoại lệ: trạng thái không thuộc danh mục, mã trống, giờ ngoài phạm vi, ngày text, trùng mã yêu cầu. Tô màu ô lỗi có kèm nhãn/giải thích, không chỉ màu. Định kỳ rà soát lỗi sau khi nạp dữ liệu từ file ngoài.
7. Thử với gõ tay, dropdown, paste một ô, paste nhiều dòng, fill handle và import/refresh nếu có. Xác nhận validation có được giữ khi thêm dòng Table; một số tình huống paste có thể ghi đè hoặc không kế thừa quy tắc. Lưu bản gốc, ghi rõ ai sửa danh mục và ngày hiệu lực.

### Danh sách phụ thuộc: lựa chọn và đánh đổi

Nếu dịch vụ phụ thuộc nhóm dịch vụ, phương án đơn giản là thêm cả hai trường và dùng bộ kiểm tra sau nhập để xác nhận cặp hợp lệ. Phương án nâng cao có thể dùng named range theo nhóm kết hợp INDIRECT, nhưng tên nhóm phải tương thích với tên range và mỗi nhóm cần quản lý. Công thức INDIRECT là volatile, khó đổi tên an toàn; không chọn nó chỉ vì nhìn như tự động. Nếu bảng lớn hoặc danh mục thường xuyên thay đổi, cân nhắc biểu mẫu/ứng dụng kiểm soát hơn Excel, hoặc Power Query để phát hiện cặp sai sau nhập.

Không có validation nào thay thế vai trò duyệt. Quy trình nhạy cảm cần xác định ai nhập, ai kiểm tra, ai phê duyệt, lưu bằng chứng và cách xử lý ngoại lệ. Bảng tính có thể giúp phát hiện lỗi, không xác minh người nhập có quyền hay dữ liệu ngoài đời đúng sự thật. Giới hạn quyền truy cập file ở nơi lưu trữ và tránh gửi bản chứa dữ liệu khách hàng qua kênh không được phép.

### Ma trận thử nghiệm

| Kiểm thử | Thao tác | Kết quả mong muốn |
|---|---|---|
| Danh mục hợp lệ | Chọn từ dropdown | Chấp nhận |
| Giá trị ngoài danh mục | Gõ trực tiếp | Stop hoặc cảnh báo đúng mức |
| Paste ngoại lệ | Dán từ file khác | Báo hậu kiểm dù validation bị vượt |
| Thêm dòng Table | Nhập bản ghi mới | Quy tắc được kế thừa hoặc phát hiện thiếu |
| Danh mục ngừng dùng | Chọn mã inactive | Không cho chọn mới, vẫn đọc lịch sử |

### Rà soát và bảo trì

Khi một danh mục đổi, xác định ảnh hưởng đến dòng lịch sử, biểu đồ, Pivot, Power Query và công thức. Thêm mục mới không đồng nghĩa sửa tên cũ; nếu ý nghĩa thay đổi, cấp mã mới và lưu mapping. Sau khi cập nhật quy tắc, dùng Data → Data Validation → Circle Invalid Data để khảo sát dữ liệu hiện có nếu phù hợp; xác minh thủ công các trường hợp bị khoanh. Thực hiện trên bản sao trước khi sửa hàng loạt.

## Bài tập thực hành

Tạo ba loại validation: danh sách trạng thái; số giờ từ 0,5 đến 24 theo bước 0,5; ngày hẹn không trước hôm nay. Thử gõ trực tiếp và dán giá trị 0.7, ngày dạng text, trạng thái lạ. Viết cột hậu kiểm để tìm lỗi do paste.

## Đáp án và giải thích chi tiết

Danh sách trạng thái lấy từ danh mục, Error Alert Stop. Quy tắc số giờ có thể là `=AND(ISNUMBER(E2),E2>=0.5,E2<=24,MOD(E2*2,1)=0)` (đổi dấu đối số tùy locale). Ngày cần là serial Excel; `=AND(ISNUMBER(D2),D2>=TODAY())`. 0.7 bị từ chối vì không phải bội số 0,5; ngày text bị hậu kiểm đánh dấu dù nhìn giống ngày; trạng thái ngoài danh mục bị chặn khi gõ nhưng nếu paste, cần cột kiểm tra `COUNTIF(DanhMuc[TrangThai],[@TrangThai])=1`. Khi làm việc với cột Table, công thức kiểm tra cần trống/blank có điều kiện riêng nếu ô chưa nhập; không xem ô trống là lỗi hay hợp lệ nếu chưa quyết định chính sách.

## Lỗi thường gặp và cách khắc phục

Dấu phân cách trong công thức Custom không khớp locale; copy công thức từ website có thể gây lỗi. Lỗi tham chiếu: cố định `$E$2` làm mọi dòng so sánh dòng 2; cần đối chiếu ô đầu của phạm vi và số dòng tương đối. Danh sách nguồn dài viết tay dễ sai chính tả; tham chiếu danh mục tốt hơn. Một ô paste có thể chép cả dữ liệu lẫn validation, ghi đè quy tắc cũ. Ngày dạng text không được nhận như ngày thật. Bật Stop không đảm bảo mọi đường nhập bị chặn. Kiểm tra dữ liệu đang có sau khi thêm quy tắc; quy tắc mới không tự chữa dữ liệu cũ.

## Checklist dùng ngay

- [ ] Quy tắc có chủ nghiệp vụ, đơn vị, phạm vi và lý do rõ ràng.
- [ ] Danh mục ổn định, mã cũ lưu lịch sử, mục ngừng dùng không còn chọn mới.
- [ ] Công thức Custom dùng đúng ô gốc và dấu phân cách locale.
- [ ] Test gõ tay, paste, import, thêm dòng Table và dữ liệu hiện hữu.
- [ ] Có hậu kiểm ngoại lệ, người xử lý và lưu vết phê duyệt.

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
