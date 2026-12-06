# 29. What-if analysis: kịch bản, Goal Seek và Data Tables

## Mục tiêu học tập

Dùng Excel để thử độ nhạy và kịch bản trên giả định minh bạch; phân biệt Goal Seek, Scenario Manager và Data Table, kiểm tra giới hạn và tránh trình bày dự báo như sự chắc chắn.

## Tình huống và giả định minh họa

Một cửa hàng cà phê SME giả định cân nhắc doanh thu theo số ly bán, giá bán và chi phí biến đổi. Các con số chỉ để hướng dẫn Excel, không phải dự báo hay khuyến nghị kinh doanh cá nhân hóa.

## Lý thuyết và khung tư duy

What-if analysis trả lời “nếu đầu vào đổi thì đầu ra tính theo mô hình thế nào?”, không chứng minh sự kiện sẽ xảy ra. Kết quả chỉ đáng tin tương xứng với giả định, chất lượng dữ liệu và cấu trúc công thức. Mô hình phải tách inputs, formulas, outputs; không gõ số giả định rải trong công thức. Ghi đơn vị, kỳ, nguồn hoặc lý do, người xác nhận và phạm vi áp dụng.

Goal Seek tìm một giá trị đầu vào để đạt một giá trị đích trong một công thức: đặt cell công thức, giá trị cần đạt, changing cell. Nó thường thay đổi một ô và tìm nghiệm số; không xử lý nhiều biến một lúc, không chứng minh nghiệm khả thi nghiệp vụ. Scenario Manager lưu một số bộ input rời rạc, hữu ích cho vài tình huống đặt tên. Data Table khảo sát một hoặc hai biến bằng cách thay lần lượt input cell và ghi output; đây không phải PivotTable và có thể tính lại nhiều lần làm workbook nặng.

Độ nhạy (sensitivity) cho thấy output thay đổi ra sao khi đầu vào đổi; kịch bản (scenario) là một bộ giả định phối hợp như thấp/cơ sở/cao. Không nên thay đồng thời nhiều yếu tố rồi quy toàn bộ biến động cho một nguyên nhân. Dùng một-chiều để cô lập biến; hai-chiều để xem tương tác giữa hai biến; xây kịch bản hợp lý và ghi logic. Tránh chọn khoảng tham số chỉ để tạo kết quả mong muốn.

Một mô hình lợi nhuận đơn giản vẫn bỏ qua tồn kho, thuế, mùa vụ, năng lực phục vụ, hoàn tiền, chi phí cố định và dòng tiền. Viết danh sách yếu tố bỏ sót. Kết quả What-if không phải kế hoạch đã phê duyệt, và không phải tư vấn tài chính cho cá nhân. Người dùng phải đánh giá rủi ro thực tế, kiểm tra số liệu và yêu cầu phê duyệt theo quy trình doanh nghiệp.

## Dữ liệu mẫu

| Đầu vào | Cơ sở giả định | Đơn vị |
|---|---:|---|
| Ly bán mỗi tháng | 3.000 | ly |
| Giá trung bình | 45.000 | đồng/ly |
| Chi phí biến đổi | 18.000 | đồng/ly |
| Chi phí cố định | 55.000.000 | đồng/tháng |
| Lợi nhuận mô hình | Doanh thu - biến phí - định phí | đồng/tháng |

Đây là số giả định, không suy ra từ thị trường Việt Nam. Mô hình chưa tính thuế, lãi vay, khấu hao, hao hụt, công suất, thay đổi giá theo kênh hoặc các yếu tố khác. Cần nêu các giới hạn này trong mọi bảng kịch bản.

## Công thức hoặc thao tác trọng tâm

Doanh thu `=SoLy*GiaBan`; chi phí biến đổi `=SoLy*ChiPhiBienDoi`; lợi nhuận mô hình `=SoLy*(GiaBan-ChiPhiBienDoi)-ChiPhiCoDinh`. Điểm hòa vốn đơn giản theo số ly `=ChiPhiCoDinh/(GiaBan-ChiPhiBienDoi)` khi giá cao hơn chi phí biến đổi. `Goal Seek`: Data → What-If Analysis → Goal Seek, Set cell là ô lợi nhuận, To value là 0, By changing cell là số ly. Dấu phân cách Excel theo locale; các phép tính đơn giản không có đối số hàm. Với hàm có nhiều đối số, sử dụng dấu `,` hoặc `;` theo Excel cài đặt.

### Tổ chức mô hình kịch bản

1. Tạo sheet `GiaDinh`, để mỗi input một dòng, đơn vị ở cột riêng, ghi nguồn hoặc nhãn “giả định học tập”, ngày và chủ sở hữu. Dùng định dạng màu riêng cho input nhưng không dựa vào màu làm tài liệu duy nhất. Khóa vùng công thức chỉ là biện pháp giảm sửa nhầm, không phải bảo mật.
2. Tạo sheet `TinhToan` tham chiếu input bằng named range hoặc địa chỉ rõ; tránh nhập số cứng trong công thức. Kiểm tra thứ nguyên: ly × đồng/ly = đồng; đồng/tháng trừ đồng/tháng. Dùng công thức trung gian doanh thu, biến phí, lãi góp, định phí, lợi nhuận để người khác dò được.
3. Tạo `KetQua` nêu kỳ, đơn vị, định nghĩa lợi nhuận và cảnh báo “kết quả mô hình, không phải cam kết”. Tính một kết quả tay độc lập để xác nhận công thức. Nếu công thức chia cho lãi góp, thêm xử lý trường hợp giá bằng hoặc thấp hơn chi phí biến đổi; không để điểm hòa vốn vô nghĩa hiển thị như số hợp lệ.
4. Với Goal Seek, tạo bản sao hoặc kiểm tra input trước vì công cụ sẽ thay giá trị ô. Xác định output công thức, target và một input thay đổi; chạy, ghi lại input trước/sau, sai số còn lại và khả năng thực tế. Goal Seek tìm một nghiệm theo mô hình, không biết số ly tối đa mà cửa hàng có thể bán.
5. Dùng Scenario Manager khi có vài bộ giả định rời: thấp/cơ sở/cao. Đặt tên rõ và chỉ lưu ô input thay đổi. So kết quả trong một bảng summary; đọc lại ô đầu vào sau khi chuyển scenario. Ghi lý do cho mỗi kịch bản, tránh gắn “xấu/tốt” nếu không có cơ sở.
6. Dùng Data Table một biến để xem lợi nhuận theo lượng bán; hai biến để xem theo lượng và giá. Ô góc bảng phải tham chiếu output, row/column input cell đúng. Mở Data → What-If Analysis → Data Table; kiểm tra bảng có chứa các giá trị giả định và đơn vị. Data Table thường dùng phép tính thay thế đầu vào, không gõ lại công thức cho từng ô.
7. So kết quả với vài điểm tính tay, xác nhận biên lợi nhuận, hòa vốn và đầu vào bất thường. Lưu phiên bản scenario, ngày, người rà soát. Nếu mô hình dùng cho quyết định có ảnh hưởng đáng kể, thêm kiểm tra độc lập từ chuyên môn phù hợp và không coi file Excel là phê duyệt.

### Bài toán mẫu và kiểm tra tay

Với giả định bảng trên, lãi góp mỗi ly là 27.000 đồng. Doanh thu là 135.000.000 đồng; biến phí 54.000.000 đồng; lợi nhuận mô hình 26.000.000 đồng/tháng. Điểm hòa vốn giản lược là khoảng 2.037,04 ly; nếu chỉ bán nguyên ly, cần làm tròn lên để đạt không lỗ theo công thức đơn giản. Đây chỉ là minh họa số học, không tính các chi phí/điều kiện ngoài mô hình.

Khi giá giảm trong khi biến phí giữ nguyên, lãi góp mỗi ly giảm và hòa vốn tăng. Nếu giá bằng biến phí, công thức chia cho 0 không có điểm hòa vốn hữu hạn để bù định phí; nếu giá thấp hơn, mỗi ly làm lỗ lớn hơn. Kết quả ấy là tín hiệu cần xem lại cấu trúc giả định và chiến lược, không phải lý do tự động thay đổi giá.

### Bảng kịch bản minh họa

| Kịch bản giả định | Ly/tháng | Giá đồng/ly | Chi phí biến đổi | Câu hỏi |
|---|---:|---:|---:|---|
| Cơ sở | 3.000 | 45.000 | 18.000 | Mốc tính cơ sở |
| Giá thấp hơn | 3.000 | 42.000 | 18.000 | Độ nhạy giá |
| Lượng thấp hơn | 2.500 | 45.000 | 18.000 | Độ nhạy lượng |

Không mặc định ba giá trị này là xác suất hoặc dự báo. Chọn biên thử dựa trên dữ liệu/giả định được ghi rõ, cập nhật theo quyết định hợp lệ.

### Kiểm soát chất lượng mô hình

Rà soát công thức bằng Show Formulas, Trace Precedents/Dependents hoặc Evaluate Formula. Kiểm tra không có circular reference vô ý, công thức không chứa số cứng, input không bị scenario cũ để lại, Data Table không tham chiếu nhầm ô. Tính lại bằng chế độ Automatic nếu file dùng calculation mode thủ công; xác nhận trạng thái tính toán. Lưu một số kết quả benchmark để phát hiện lỗi sau khi thay công thức.

## Bài tập thực hành

Tính lợi nhuận ở mốc cơ sở; dùng Goal Seek tìm số ly để lợi nhuận bằng 0. Tạo Data Table một biến với số ly từ 1.500 đến 3.000 cách 500, sau đó thử giá 42.000. Nêu ít nhất bốn giả định chưa được mô hình hóa.

## Đáp án và giải thích chi tiết

Lãi góp 27.000 đồng/ly. Lợi nhuận tại 3.000 ly là 3.000×27.000−55.000.000 = 26.000.000 đồng. Goal Seek với lợi nhuận = 0 và thay ô số ly cho kết quả xấp xỉ 2.037,04; bán theo số nguyên cần ít nhất 2.038 ly theo mô hình đơn giản. Data Table phải cho thấy lợi nhuận tăng tuyến tính 27.000 đồng cho mỗi ly tăng, khi input khác cố định. Giá 42.000 tạo lãi góp 24.000, làm giảm lợi nhuận tại 3.000 ly xuống 17.000.000. Mô hình bỏ qua thuế, lương theo ca, hao hụt, công suất/khách vắng, biến động mix sản phẩm; các giả định này cần được ghi thay vì giả vờ dự báo chính xác.

## Lỗi thường gặp và cách khắc phục

Goal Seek sửa input và nghiệm có thể không khả thi; không lưu trạng thái kịch bản sau khi chạy dẫn đến người sau tưởng đó là cơ sở. Data Table chọn nhầm row/column input cell khiến bảng trống hoặc không nhạy. Công thức chứa input hard-coded làm thay đổi ô không ảnh hưởng đầu ra. Đơn vị sai (nghìn đồng lẫn đồng) tạo kết quả lớn gấp 1.000 lần. Dùng AVERAGE tỷ lệ thay vì tỷ lệ có trọng số có thể làm sai ý nghĩa. Bỏ trường hợp mẫu số bằng 0. Scenario có nhiều biến nhưng chỉ ghi một biến làm người đọc không biết khác biệt. Không trình bày một kịch bản như dự báo chắc chắn hoặc khuyến nghị đầu tư.

## Checklist dùng ngay

- [ ] Inputs, outputs, đơn vị, kỳ, nguồn và giả định tách rõ.
- [ ] Công thức không gõ số giả định rải rác; kiểm tra chiều đơn vị.
- [ ] Goal Seek/Scenario/Data Table dùng đúng ô và lưu trạng thái.
- [ ] Tính tay điểm chuẩn, biên và mẫu số bằng/nhỏ hơn 0.
- [ ] Nêu giới hạn, yếu tố bỏ sót và yêu cầu rà soát/phê duyệt.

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
