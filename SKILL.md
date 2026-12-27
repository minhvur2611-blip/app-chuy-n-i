---
name: chuyen-doi-sapo-v3
description: Chuyển file Excel từ Sapo V2 hoặc KiotViet sang file nhập Sapo V3 (sản phẩm, quy đổi, combo KiotViet, khách hàng, nhà cung cấp, công nợ). Dùng khi người dùng đưa file và nhờ chuyển sang Sapo V3.
---
# Chuyển đổi sang Sapo V3
Chỉ dùng script, không tự viết lại quy tắc. Nói tiếng Việt dễ hiểu, không đưa mã hay tên biến ra cho người dùng.

Chạy ở thư mục gốc của dự án, nơi có cli.py (cần pandas, openpyxl):
- Xem file: `python cli.py info FILE`
- Sản phẩm: `python cli.py convert FILE --out KQ`
  - V2: thêm `--branch "LC_<kho>_Tồn kho ban đầu*=Tên chi nhánh"` cho từng kho (hỏi người dùng tên chi nhánh), `--combo`, `--quydoi` nếu có file.
- Khách hàng: thêm `--type kh`. Nhà cung cấp: thêm `--type ncc`.

Lỗi dữ liệu không chặn chuyển đổi: chuyển luôn, rồi nói ngắn gọn số dòng cần lưu ý. Không tạo file báo cáo.
Dòng không có tên khách được bỏ. Không in thông tin cá nhân của khách ra khung chat.
Giới hạn: V2 chưa xuất file combo; công nợ nhà cung cấp chỉ làm cho KiotViet.

Trước khi sửa hoặc mở rộng, đọc QUY_TAC_CHUYEN_DOI.md ở thư mục gốc.

Lệnh đầy đủ: HUONG_DAN_CLI.md. Chỉ chạy `capnhat` khi người dùng nói đã sửa xong và đồng ý ghi vào file gốc.
