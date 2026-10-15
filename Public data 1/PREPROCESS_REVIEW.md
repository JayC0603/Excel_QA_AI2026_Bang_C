# Rà soát tiền xử lý và các trường hợp biên

Phạm vi: dữ liệu XLSX OOXML và câu hỏi tiếng Anh như bộ công khai. Không có bảo đảm bao phủ mọi cấu trúc Excel hoặc mọi cách diễn đạt. Bộ giải không đọc đáp án mẫu khi chạy; đáp án mẫu chỉ dùng đánh giá riêng.

## Lớp tiền xử lý đã triển khai

| Trường hợp | Cách xử lý | Giới hạn hoặc quyết định |
|---|---|---|
| Unicode, NBSP, ký tự vô hình, khoảng trắng | NFKC, bỏ zero-width/BOM, gộp khoảng trắng | Giữ giá trị gốc trong `raw_sheets` và báo cáo changes |
| Nhãn ngắt dòng | Gộp xuống dòng; nối từ bị ngắt `Trans-\nportation` | Từ có dấu gạch nối thật có thể mơ hồ; xem raw khi cần |
| Số lưu dạng chuỗi | Nhận dạng số Anh, dấu âm, dấu ngoặc, scientific notation | Không tự suy đoán locale từ một ô |
| `1,234` và `1,25` | Chuyển 1,234 thành 1234; giữ 1,25 và báo mơ hồ | Không coi dấu phẩy thập phân là phân cách nghìn |
| Mã có số 0 đầu | Giữ `0012` là chuỗi | Không làm mất mã định danh |
| Phần trăm dạng chữ | `12.5%` thành 12.5, lưu danh sách ô đã chuyển | Giá trị là điểm phần trăm |
| Phần trăm định dạng Excel | Giữ số lưu trong ô, ghi chú định dạng | 0.125 vẫn là 0.125; AI phải đổi đơn vị nếu cần |
| Ngày serial Excel | Giữ số serial và ghi nhận date style phổ biến | Hệ ngày 1900/1904 được đọc từ workbook |
| Ngày ISO | Chuyển ngày ISO trong ô kiểu ngày hoặc cột ngày đã nhận diện | `dd/mm/yyyy` và `mm/dd/yyyy` chưa tự suy đoán |
| Ô gộp | Giữ vùng gộp, tạo các lớp tiêu đề theo cột | Không điền lan số liệu vào ô trống |
| Tiêu đề nhiều tầng | Chỉ mục các ô tiêu đề và anchor ô gộp | Đây là gợi ý; chưa phải phân đoạn bảng tổng quát |
| Nhãn hàng lặp | Ghi danh sách tọa độ cùng nhãn | Chọn đúng phạm vi TOTAL/Men/Women vẫn cần kiểm tra |
| Nhóm cha, nhóm con và tổng | Giữ nguyên bố cục; prompt và local solver kiểm tra phạm vi | Không tự cộng tất cả hàng; chưa có cây phân cấp tổng quát |
| Đơn vị nghìn, triệu, phần trăm | Giữ số và phần ghi đơn vị trong bảng | Không tự nhân 1.000 |
| Ô rỗng hoặc `-`, `..`, `N/A` | Ghi cảnh báo, chặn khi dùng như dữ liệu | Không đổi thành 0 |
| Công thức có cached value | Dùng giá trị lưu sẵn | Không xác định được cache có lỗi thời hay không |
| Công thức không cached value | Cảnh báo; không cho tra cứu thành số | Không có engine tính lại Excel |
| Lỗi Excel mọi mã | Dựa trên cell type `e`, từ chối khi sử dụng | Bao gồm #SPILL!, #REF!, #DIV/0! |
| Sheet/hàng/cột ẩn | Giữ dữ liệu, ghi trạng thái | Không loại bỏ mặc định |
| File hỏng hoặc không tồn tại | Cô lập lỗi theo workbook, tiếp tục workbook khác | Câu liên quan để trống, thoát mã 2 |
| Sheet rỗng/nhiều sheet | Đọc đầy đủ; local chỉ chạy khi cấu trúc không mơ hồ | Còn lại dùng AI |
| Trùng ID, ID rỗng, query rỗng | Từ chối đầu vào không hợp lệ | Không âm thầm gộp câu hỏi |
| Path vượt thư mục đầu vào | Chặn bằng đường dẫn resolve | Chặn output/trace đè dữ liệu đầu vào |
| Tuổi bằng nhau | Local từ chối khi vị trí hoặc biên top-k mơ hồ | Chuyển AI; thể lệ cần quy ước xử lý hòa |
| Câu có bộ lọc giới tính/chủng tộc | Local tổng ngành từ chối mẫu có bộ lọc | Không dùng nhầm tổng chung cho câu có điều kiện |
| Đáp án số nhiều phần | Ép đúng kiểu và số lượng khi nhận diện rõ | Không JOIN chuỗi số thay cho list expression |
| Số rất lớn, làm tròn, âm 0 | Mở precision Decimal, ROUND_HALF_UP, chuẩn hóa 0.00 | Phép tính trung gian vẫn dùng số Python int/float |
| API lỗi, JSON lỗi, kế hoạch sai | Hai lượt có deadline chung; lượt sửa nhận kế hoạch lỗi | Lỗi vẫn có thể tồn tại sau hai lượt |
| API quá chậm | Giữ kết quả đã nhận, ghi CSV trước khi kết thúc | Runtime không thể bảo đảm accuracy khi dịch vụ lỗi |

## Kiểm thử thực hiện

- Đọc dữ liệu công khai và so sánh kế hoạch có tọa độ với đáp án mẫu.
- XLSX tổng hợp bằng thư viện chuẩn: số dạng chữ, phần trăm, ISO date, hệ 1904, missing marker, công thức thiếu cache, Excel error và dữ liệu ẩn.
- Đổi giá trị: kết quả phải thay đổi theo dữ liệu; đổi ID, đổi sheet, dịch hàng/cột với bài tuổi.
- Kiểm tra SHA-256 tệp XLSX trước/sau để xác nhận không sửa đầu vào.
- CLI tiền xử lý không gọi API, cô lập workbook hỏng, không cho ghi đè đầu vào.
- API giả lập: lỗi kế hoạch, sửa lỗi và deadline.

Các kiểm thử offline không chứng minh độ chính xác hoặc thời gian của model thật sau khi thay prompt. Cần benchmark lại, lưu thư mục kết quả riêng.

## Trường hợp còn cần xử lý bằng AI hoặc bổ sung sau

Ảnh/chart/pivot thay cho ô dữ liệu; XLS/XLSB, workbook mã hóa; công thức cần tính lại; ô ngày theo locale mơ hồ; cấu trúc bảng xoay hoặc nhiều bảng đan xen; định dạng số tài chính tùy chỉnh; câu hỏi tiếng Việt; quy ước hòa thứ hạng; bộ lọc phức tạp. Bộ hiện tại không hứa giải chính xác các trường hợp này. Các bảng rất lớn vẫn có thể vượt context API vì chưa có bộ truy xuất vùng bảng tổng quát.

Chế độ audit ghi đầy đủ changes/warnings/headers; chế độ giải chỉ gửi ngữ cảnh gọn và dữ liệu chuẩn hóa để tránh gửi cả bản raw lặp lại.
