# Sổ quy tắc chuyển đổi sang Sapo V3
Dùng cho người làm app hoặc AI. Đọc file này trước khi sửa mã hay làm app mới.
Chưa rõ thì hỏi người dùng, không đoán.

## Nguyên tắc chung
- Lỗi dữ liệu không chặn chuyển đổi. Không bắt sửa tay. Sai mà chưa có quy tắc thì giữ nguyên ở đúng cột.
- Chỉ xuất dữ liệu cần nhập, không xuất file báo cáo. Cảnh báo hiện trên màn hình bằng câu thường.
- Bỏ dòng trống hoàn toàn và dòng khách hàng, nhà cung cấp không có tên.
- Không ghi đè file gốc.

## Sản phẩm
- KiotViet: theo `kiotviet.py` (gồm quy đổi ngược, combo). Tồn âm thành 0.
- V2: theo `core.py`. Tồn âm, hàng theo lô thành 0. Giá vốn nhiều kho lấy bình quân hoặc kho được chọn.
- V2 combo: 22 cột; Alias không trùng file thường; dòng thành phần chỉ có Alias, SKU tham chiếu, Số lượng.
- V2: loại khỏi file thường các mã SKU của combo và quy đổi.
- V2 quy đổi: Alias lấy theo SKU tham chiếu trong file thường V3. Không có cột thuộc tính, mã bảng giá.

## Khách hàng, nhà cung cấp, công nợ (`doitac.py`)
- Quốc gia là `Vietnam`.
- Địa chỉ: thiếu phường thì đối chiếu tỉnh và quận. Không khớp thì giữ chữ gốc (Sapo có thể từ chối, cần nhập thử).
- Công nợ khách (V2 và KiotViet): giữ nguyên dấu. Có nợ mà SĐT trống hoặc sai thì cấp số từ 0900000001, không trùng.
- Khách không nợ giữ SĐT gốc. Khách nợ dùng chung một số hợp lệ chưa đưa vào file công nợ.
- Công nợ nhà cung cấp mới làm cho KiotViet.

## Chưa làm
- V2: công nợ nhà cung cấp.
- Chưa xác nhận mẫu nhập V3 thật: tên cột `Giá`, `Giá vốn` khác cột trong file mẫu `PL_Giá bán lẻ`, `LC_..._Giá vốn khởi tạo*`.

## Lỗi đã gặp, app mới phải tránh
| Lỗi | Cách tránh |
|---|---|
| `1,620,000` mất giá, `100,000` thành 100 | Bỏ dấu phân cách hàng nghìn ở cột giá |
| Thiếu cột tùy chọn làm app dừng | Đọc cột theo kiểu có thể vắng |
| Dòng trống bị điền mặc định, file phình to | Lọc dòng trống trước khi chuyển |
| File tải về là trang "Cookie check" | Bản web: tạo file trên trình duyệt, tải bằng Blob |
| File .xlsx nặng do không nén | SheetJS: `compression:true` |
| File .zip hỏng | Tải từng file .xlsx |
| Tải lên là báo "Không đọc được file" | Đọc Excel trên trình duyệt, hiện lỗi thật |

## Cách kiểm tra sau mỗi lần sửa
1. Số dòng vào và ra khớp, trừ các dòng được loại theo quy tắc.
2. Tổng giá bán, giá vốn, tồn kho khớp file gốc (trừ phần tồn được đưa về 0).
3. Mã không bị trùng giữa file thường, quy đổi, combo.
4. File mở được bằng Excel.
5. Nhập thử 10 dòng lên Sapo V3.

## Thêm nguồn dữ liệu mới
Cần: file xuất thật (đã ẩn thông tin khách), mẫu nhập V3, quy tắc nối cột.
Làm bộ quy tắc riêng cho nguồn đó, không dùng lại cách nối cột của V2 hay KiotViet.

## Định dạng số
Giá, giá vốn, tồn kho, khối lượng, số lượng, công nợ ghi thành số thuần, không dấu phẩy hàng nghìn. Không làm tròn. Mã hàng, mã vạch, số điện thoại giữ dạng chữ.
