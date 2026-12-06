# 24. Dynamic formulas: FILTER, SORT, UNIQUE và vùng spill có kiểm soát

## Mục tiêu học tập

Dùng mảng động để tạo danh sách, lọc dữ liệu và bảng kết quả tự co giãn, hiểu vùng spill, xử lý đầu ra rỗng và tránh lỗi tham chiếu.

## Tình huống và giả định minh họa

Một doanh nghiệp bán lẻ ở Cần Thơ tổng hợp giao dịch giả định trong Table `DonHang`; quản lý cần danh sách khách hàng duy nhất và đơn chưa giao mà không sao chép công thức xuống 500 dòng. Ví dụ phục vụ thực hành, không phải số liệu thị trường.

## Lý thuyết và khung tư duy

Excel hỗ trợ mảng động sẽ trả về nhiều kết quả từ một công thức. Công thức đặt tại một ô đầu ra; các giá trị tràn (spill) sang các ô kế cận tạo thành vùng spill. `FILTER` lọc hàng theo điều kiện, `SORT` sắp xếp, `UNIQUE` tạo danh sách duy nhất. Có thể ghép chúng: `=SORT(UNIQUE(DonHang[KhachHang]))`. Ký hiệu `#` sau ô đầu ra, ví dụ `H2#`, tham chiếu toàn bộ vùng spill hiện thời thay vì cố đoán độ dài.

Khác với công thức mảng kiểu cũ cần chọn vùng và xác nhận đặc biệt, mảng động tự tính kích cỡ đầu ra theo dữ liệu. Điều đó giảm thao tác kéo công thức và giúp báo cáo cập nhật khi nguồn thay đổi; đồng thời tạo ra rủi ro mới: một ô có dữ liệu, ô gộp hoặc bảng khác chắn đường khiến `#SPILL!`. Công thức tràn thường không thể đặt bên trong Excel Table vì Table cần một giá trị theo từng dòng; đặt công thức ở ngoài Table, dành vùng trống làm đầu ra.

Mảng động cần phiên bản Excel có hỗ trợ. Người dùng Excel cũ có thể thấy `_xlfn` hoặc lỗi tương thích. Trước khi phân phối workbook, kiểm tra phiên bản đích và cân nhắc Power Query hoặc PivotTable khi cần tương thích rộng. Mảng trong Excel tính theo cấu hình vùng; dấu phân cách đối số có thể là `,` hoặc `;`, nhưng toán tử mảng trong một số thiết lập địa phương còn có quy ước khác. Luôn kiểm tra trong Excel cài đặt thực tế thay vì thay dấu cơ học trong mọi công thức.

Nên thiết kế công thức sao cho ý nghĩa kinh doanh rõ: điều kiện FILTER là biểu thức logic cùng chiều dài với vùng nguồn, SORT dùng đúng chỉ số cột cần sắp xếp, UNIQUE trả kết quả theo phạm vi xác định. Không dùng hàm động để che dữ liệu gốc hoặc thay bước phê duyệt; đầu ra tràn là kết quả tính toán, không phải vùng nhập liệu.

## Dữ liệu mẫu

| MaDon | KhachHang | KhuVuc | TrangThai | DoanhThu |
|---|---|---|---|---:|
| DH-701 | An Phat | Tay Nam Bo | Chờ giao | 3200000 |
| DH-702 | Minh Chau | Tay Nam Bo | Đã giao | 1800000 |
| DH-703 | An Phat | Đông Nam Bộ | Chờ giao | 2450000 |
| DH-704 | Hòa Bình | Tây Nam Bộ | Đã giao | 4100000 |

Các tên và số liệu là giả định minh họa. Đưa dữ liệu vào Table tên `DonHang`; nên chuẩn hóa khoảng trắng và giá trị trạng thái trước khi UNIQUE để tránh xem “An Phat” và “An Phat ” như hai giá trị khác nhau.

## Công thức hoặc thao tác trọng tâm

Danh sách khách không lặp: `=SORT(UNIQUE(DonHang[KhachHang]))`. Danh sách đơn chờ giao, theo doanh thu giảm dần: `=SORT(FILTER(DonHang[[MaDon]:[DoanhThu]],DonHang[TrangThai]="Chờ giao","Không có đơn"),5,-1)`. Trong thiết lập dùng dấu chấm phẩy: `=SORT(FILTER(DonHang[[MaDon]:[DoanhThu]];DonHang[TrangThai]="Chờ giao";"Không có đơn");5;-1)`. Chỉ số cột `5` được tính trong mảng được chọn, không phải cột thứ năm trên sheet. Nếu FILTER chỉ trả một cột, chỉ số SORT phải phù hợp mảng đó. Tham chiếu toàn bộ danh sách tràn đặt ở H2 bằng `=H2#` trong hàm khác nếu phiên bản cho phép.

### Cách dựng công thức

1. Kiểm tra Excel có `FILTER`, `SORT`, `UNIQUE` hay không; thử trên một workbook nhỏ. Lưu bản dự phòng cho người dùng phiên bản cũ. Dùng Table làm nguồn để công thức tự nhận thêm giao dịch mà không phải sửa đoạn A2:A500.
2. Chọn một vùng đầu ra trống ngoài Table; không gộp ô, không đặt ghi chú hay công thức sát dưới vùng có thể nở. Viết `=UNIQUE(DonHang[KhachHang])`, sau đó thêm `SORT` nếu báo cáo cần thứ tự ổn định. Tránh xếp dữ liệu thủ công lên vùng spill vì nó sẽ mất khi kết quả đổi.
3. Kiểm tra từng điều kiện `FILTER`. Một biểu thức như `DonHang[TrangThai]="Chờ giao"` tạo đúng một giá trị TRUE/FALSE cho mỗi dòng. Để ghép điều kiện AND, nhân hai biểu thức logic; OR thường dùng phép cộng, nhưng chỉ sau khi đã hiểu kiểu TRUE/FALSE chuyển thành 1/0. Dùng ngoặc để thể hiện ý định. Tránh ghép hai vùng khác chiều dài.
4. Thêm đối số `if_empty` để khi không có dòng phù hợp công thức trả thông điệp thay vì `#CALC!`. Nếu kết quả cần tính tiếp, thông điệp dạng chữ có thể không phù hợp; hãy chọn cách kiểm tra số lượng trước hoặc dùng cấu trúc IF tách nhánh. Đừng dùng `IFERROR` bao trùm mọi thứ để che lỗi nguồn.
5. Khi dùng `SORT`, đặt `sort_index` theo vị trí bên trong mảng trả về và `sort_order` là 1 tăng dần hoặc -1 giảm dần. Nếu cần xếp theo cột không hiển thị, có thể `SORTBY` theo cột khác khi phiên bản hỗ trợ. Kiểm tra kết quả bằng một mẫu nhỏ đã tự sắp xếp.
6. Đặt nhãn mô tả ô công thức, chẳng hạn “Danh sách khách đang có đơn”, ghi ngày cập nhật và không nhập dữ liệu thủ công vào vùng tràn. Tham chiếu `H2#` giúp danh sách downstream co giãn, nhưng công thức tham chiếu cần được kiểm tra khi đầu ra rỗng hoặc H2 bị xóa.
7. Thử thay dữ liệu nguồn: thêm khách mới, thêm dòng trùng, thay trạng thái, rồi xóa hết dòng khớp. Kiểm tra số lượng và thứ tự kết quả. Cuối cùng thử tạo một chướng ngại trong vùng spill để xác nhận có thể nhận biết, khắc phục `#SPILL!` bằng cách xóa hoặc di chuyển ô chắn, không xóa công thức gốc.

### Phân tích hiệu năng và khả năng bảo trì

Mảng động tiện lợi nhưng không phải lúc nào cũng nhanh hơn. Một công thức tràn chạy trên hàng trăm nghìn dòng hoặc lặp nhiều hàm trên toàn cột có thể khiến thời gian tính lại tăng. Ưu tiên nguồn Table có đúng kích thước, tạo một danh sách chuẩn dùng lại thay vì lặp `UNIQUE` hàng chục lần, và tránh tính toán các kết quả trung gian trùng nhau. Khi workbook có nhiều phụ thuộc, đặt đầu ra ở sheet riêng và ghi rõ ô neo để người dùng hiểu vùng tràn.

Không đặt công thức động trong vùng có dữ liệu nhập hoặc trong Table; Excel cần quyền sử dụng vùng spill. Công thức mảng động có thể thay đổi kích thước sau khi lọc hoặc thêm dữ liệu; các biểu đồ, xác thực dữ liệu và tên phạm vi nên tham chiếu đến đầu ra tràn đúng cách. Tên định nghĩa có thể dùng tham chiếu `=Sheet1!$H$2#` nếu phiên bản hỗ trợ. Trước khi chia sẻ, mở trên phiên bản người nhận và kiểm tra thay thế tương thích; định dạng ngày, số và tên hàm có thể khác theo môi trường.

### Bảng kiểm thử kết quả

| Tình huống | Kết quả mong đợi | Cần rà soát |
|---|---|---|
| Thêm khách mới | Danh sách UNIQUE dài thêm một tên | Nguồn phải nằm trong Table |
| Thêm bản ghi cùng khách | Danh sách không tăng số tên | Khoảng trắng đầu/cuối |
| Không có đơn khớp | Thông điệp if_empty | Không làm downstream tính nhầm |
| Có ô chắn spill | `#SPILL!` có thể xử lý | Xác định ô chắn, không xóa dữ liệu gốc |

### Gợi ý quyết định công cụ

Chọn FILTER/SORT/UNIQUE cho báo cáo nhanh, linh hoạt trong workbook hiện đại; chọn PivotTable khi người dùng cần kéo-thả phân tích; chọn Power Query khi cần lặp lại các bước nhập và chuẩn hóa; chọn cơ sở dữ liệu/BI khi nguồn, dung lượng hay kiểm soát truy cập vượt khả năng một file. Một công thức ngắn không có nghĩa là logic đơn giản: chủ sở hữu cần biết điều kiện, vùng nguồn, hành vi khi không có kết quả và phiên bản tối thiểu.

## Bài tập thực hành

Tạo danh sách khách hàng duy nhất đã sắp xếp; tạo bảng hai cột gồm MaDon và DoanhThu cho đơn `Chờ giao`, sắp theo doanh thu giảm dần. Sau đó đổi tất cả trạng thái sang `Đã giao` và quan sát đầu ra. Thử đặt ghi chú vào một ô trong vùng tràn rồi xử lý tình huống.

## Đáp án và giải thích chi tiết

`=SORT(UNIQUE(DonHang[KhachHang]))` trả ba khách theo thứ tự chữ cái. Công thức FILTER/SORT ở trên trả DH-703 trước DH-701 vì 2.450.000 lớn hơn 3.200.000? Lưu ý phải tính chính xác theo trường dữ liệu: 3.200.000 lớn hơn 2.450.000, nên DH-701 đứng trước DH-703. Nếu chỉ cần hai cột, chọn các cột `MaDon` và `DoanhThu` phù hợp hoặc tạo một công thức CHOOSECOLS nếu bản Excel có hỗ trợ. Khi không còn đơn chờ giao, `if_empty` trả “Không có đơn”. Ghi chú trong vùng tràn làm Excel báo `#SPILL!`; xóa ghi chú chỉ khi nó không có giá trị, nếu cần giữ thì chuyển ghi chú ra vùng riêng. Xác nhận nguồn Table còn đủ bốn dòng và kết quả có tính cả dòng mới nếu thêm.

## Lỗi thường gặp và cách khắc phục

`#SPILL!` thường không phải sai cú pháp mà là vùng kết quả bị chắn, có ô gộp, chạm mép trang tính hoặc công thức không đặt đúng vị trí. `#CALC!` có thể xuất hiện khi FILTER không có kết quả mà thiếu `if_empty`. `#NAME?` có thể báo hàm chưa được hỗ trợ hoặc tên bảng gõ sai. UNIQUE có thể coi giá trị có dấu cách cuối là một mục khác; chuẩn hóa bằng TRIM ở bước nguồn, không chỉ bằng mắt. SORT sai chỉ số cột sẽ sắp nhầm; thử trên dữ liệu nhỏ. Công thức mảng động trong Table hoặc tệp định dạng cũ có thể không hoạt động như kỳ vọng; kiểm tra phiên bản và định dạng tệp trước khi chuyển cho người khác.

## Checklist dùng ngay

- [ ] Xác nhận phiên bản hỗ trợ các hàm mảng động.
- [ ] Nguồn Table có tên, loại dữ liệu và nội dung đã chuẩn hóa.
- [ ] Vùng đặt công thức đủ rộng, không có ô chắn hoặc ô gộp.
- [ ] FILTER có xử lý không có dòng phù hợp; chỉ số SORT đúng.
- [ ] Thử thêm/xóa nguồn, so sánh kết quả, kiểm tra người nhận mở tệp.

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
