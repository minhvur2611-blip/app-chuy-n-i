### CLI là gì (dành cho người rành máy tính)
Là cách chạy app bằng câu lệnh. AI chạy được lệnh trên máy bạn (Claude Code, Antigravity CLI) sẽ gõ lệnh thay bạn.

### Chuẩn bị một lần
1. Cài Python (đánh dấu **Add Python to PATH**) rồi bấm `chay_app.bat` một lần để cài thư viện.
2. Mở **PowerShell**, cài một trong hai công cụ:
   - Claude Code: `irm https://claude.ai/install.ps1 | iex`
   - Antigravity CLI: `irm https://antigravity.google/cli/install.ps1 | iex`

### Dùng với AI
1. Trong PowerShell gõ `cd` kèm đường dẫn thư mục app, ví dụ `cd D:\app`.
2. Gõ `claude` hoặc `agy`, đăng nhập.
3. Nói bằng tiếng Việt, ví dụ:
   - `Chuyển file D:\dulieu\kiot.xlsx sang Sapo V3`
   - `Kiểm tra file D:\dulieu\sp_v2.xlsx, tạo file lỗi, chưa chuyển`
   - `Tôi sửa xong file lỗi rồi, cập nhật vào file gốc rồi chuyển đổi`
4. AI xin phép chạy lệnh thì đọc rồi mới đồng ý.

### Tự gõ lệnh
| Việc | Lệnh |
|---|---|
| Xem file | `py cli.py info FILE.xlsx` |
| Soát, tạo file lỗi | `py cli.py check FILE.xlsx --out KQ` |
| Ghi phần đã sửa về file gốc | `py cli.py capnhat FILE.xlsx --loi KQ\file_loi_de_sua.xlsx` |
| Chuyển sản phẩm KiotViet | `py cli.py convert FILE.xlsx --out KQ` |
| Chuyển sản phẩm V2 | `py cli.py convert FILE.xlsx --out KQ --branch "LC_CN1_Tồn kho ban đầu*=CN1"` |
| Khách hàng, nhà cung cấp | thêm `--type kh` hoặc `--type ncc` |

Đường dẫn có dấu cách thì đặt trong dấu ngoặc kép. AI đọc được nội dung file bạn đưa, nên hãy thử bằng dữ liệu giả trước.
