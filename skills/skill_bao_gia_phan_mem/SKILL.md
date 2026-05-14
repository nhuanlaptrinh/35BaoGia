---
name: skill_bao_gia_phan_mem
description: Lập báo giá dịch vụ viết phần mềm bằng tiếng Việt từ bảng định mức có sẵn; tự chọn hạng mục phù hợp khi thiếu thông tin, tạo bảng báo giá chuyên nghiệp và xuất Excel để demo hoặc gửi khách.
---

# Skill Báo Giá Phần Mềm

## Khi dùng skill này

Dùng khi cần lập báo giá phần mềm, website, web app, CRM, quản lý kho, tự động hóa, chatbot AI, OCR, tích hợp Google Sheet/Excel, email/Zalo, triển khai server hoặc bảo trì.

Mặc định không hỏi lại khách hàng trong bước tạo báo giá demo. Nếu thiếu thông tin, tự giả định theo quy mô nhỏ đến vừa và ghi rõ giả định trong phần ghi chú.

## File chuẩn để người dùng chỉnh sửa

File chuẩn nằm ở:

```text
Mau_Chuan_Bao_Gia_Phan_Mem.xlsx
```

Trong skill cũng có một bản dự phòng:

```text
skill_bao_gia_phan_mem/templates/Mau_Chuan_Bao_Gia_Phan_Mem.xlsx
```

Người dùng chỉnh trực tiếp trên file Excel này, không chỉnh JSON trước.

Các sheet quan trọng:

- `00_Cau_Hinh`: thông tin đơn vị, VAT, tiến độ thanh toán, điều khoản.
- `01_Dinh_Muc_Chuan`: bảng định mức chuẩn để sửa giá/hạng mục.
- `02_Nhu_Cau_Mau`: nhu cầu mẫu và mã hạng mục gợi ý.
- `03_Bao_Gia_Mau`: layout báo giá chuẩn. File xuất ra phải bám theo layout này.
- `04_Prompt_AI`: prompt mẫu để dạy học viên.

Sau khi chỉnh Excel, xuất JSON cho AI/script đọc:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\xuat_json_tu_template.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx
```

## Quy trình nhanh

1. Xác định nhu cầu ngắn gọn của khách hoặc bài demo.
2. Chọn hạng mục từ sheet `01_Dinh_Muc_Chuan` trong file mẫu chuẩn.
3. Ưu tiên mức giá `tiêu chuẩn` nếu người dùng không nói rõ.
4. Xuất báo giá gồm: thông tin dự án, bảng hạng mục, tạm tính, VAT, tổng thanh toán, tiến độ thanh toán, ghi chú phạm vi.
5. Dùng script `scripts/tao_bao_gia.py` để tạo file Excel. Script sẽ đọc file mẫu chuẩn, cập nhật JSON rồi xuất báo giá.

## Cách chạy script

Từ thư mục dự án:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\tao_bao_gia.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx --nhu-cau "Phần mềm quản lý bán hàng nội bộ cho đội sale nhỏ"
```

Chọn nhu cầu mẫu:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\tao_bao_gia.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx --ma-nhu-cau NC01
```

Chọn mức giá:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\tao_bao_gia.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx --ma-nhu-cau NC03 --muc-gia "tiêu chuẩn"
```

Thêm tên khách hàng:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\tao_bao_gia.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx --nhu-cau "Chatbot nội bộ hỏi đáp tài liệu công ty" --khach-hang "Công Ty DXC"
```

Kết quả mặc định nằm trong `outputs/bao_gia/`.

## Nguyên tắc báo giá

- `Cơ bản`: nhu cầu nhỏ, ít màn hình, ít người dùng, ít tích hợp.
- `Tiêu chuẩn`: nhu cầu phổ biến, phù hợp phần lớn demo và dự án nội bộ.
- `Nâng cao`: nhiều phòng ban, nhiều dữ liệu, nhiều tích hợp hoặc có AI/phân quyền phức tạp.

Nếu không chắc, chọn `tiêu chuẩn`.

## Câu lệnh mẫu cho AI

```text
Dựa vào định mức có sẵn của skill báo giá, hãy lập báo giá cho nhu cầu: [nhu cầu].
Ưu tiên mức giá tiêu chuẩn. Nếu thiếu thông tin, tự giả định theo quy mô nhỏ đến vừa, không hỏi lại.
Xuất kết quả thành file Excel, có bảng hạng mục, tổng tiền, VAT, tiến độ thanh toán và ghi chú phạm vi.
```
