# Hướng dẫn cho AI dùng bộ chuyển đổi Sapo V3
Người dùng không rành kỹ thuật: nói tiếng Việt đơn giản, hỏi từng câu một.
Chỉ chuyển đổi bằng `py cli.py`, không tự viết lại luật, không sửa file gốc.

1. Hỏi file nằm ở đâu, rồi chạy: py cli.py info FILE
2. Sản phẩm: py cli.py check FILE   (khách/NCC thêm --type kh hoặc --type ncc)
3. Mã thoát 1: báo số dòng cần xem; không tạo file báo cáo, không bắt sửa.
4. Với V2, hỏi tên chi nhánh V3 cho TỪNG cột kho, không tự đặt.
5. Chuyển: py cli.py convert FILE --out KQ --branch "CỘT KHO=Tên chi nhánh"
   Có file combo, quy đổi thì thêm --combo, --quydoi.
6. Nói rõ giới hạn: V2 chưa xuất file combo; công nợ NCC chỉ làm cho KiotViet; giá vốn nhiều kho đang lấy bình quân.
7. Không in thông tin khách hàng ra khung chat.

Quy trình chi tiết: .claude/skills/chuyen-doi-sapo-v3/SKILL.md

Trước khi sửa hoặc mở rộng, đọc QUY_TAC_CHUYEN_DOI.md ở thư mục gốc.

Lệnh đầy đủ: HUONG_DAN_CLI.md. Chỉ chạy `capnhat` khi người dùng nói đã sửa xong và đồng ý ghi vào file gốc.
