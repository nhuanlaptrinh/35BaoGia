# Bài giảng demo: Dùng AI lập báo giá phần mềm từ định mức có sẵn

## 1. Mục tiêu của bài học

Sau bài này, học viên có thể:

- Hiểu cách một bảng báo giá phần mềm được tạo ra.
- Biết dùng bảng định mức có sẵn để chọn hạng mục và tính giá.
- Không cần biết lập trình vẫn có thể làm báo giá cơ bản.
- Biết cách ra lệnh cho AI tạo báo giá nhanh, rõ ràng và chuyên nghiệp.

Điểm quan trọng của bài học:

> Chúng ta không bắt đầu bằng việc hỏi khách hàng quá nhiều.  
> Chúng ta bắt đầu bằng một bộ định mức có sẵn, sau đó chọn đúng hạng mục phù hợp với nhu cầu.

---

## 2. Tư duy đơn giản

Khi làm báo giá phần mềm, nhiều người thường nghĩ:

- Phải biết kỹ thuật.
- Phải biết code.
- Phải khảo sát rất nhiều.
- Phải tính toán phức tạp.

Trong demo này, cách làm đơn giản hơn:

> Có bảng định mức rồi thì chỉ cần chọn hạng mục, chọn số lượng, chọn mức giá, sau đó để AI trình bày thành báo giá.

Ví dụ:

Khách muốn làm phần mềm quản lý bán hàng nội bộ.

Ta không cần phân tích sâu ngay. Ta chỉ cần chọn các nhóm thường có trong phần mềm này:

- Đăng nhập và phân quyền.
- Quản lý khách hàng.
- Quản lý báo giá hoặc đơn hàng.
- Dashboard tổng quan.
- Báo cáo Excel.
- Triển khai hệ thống.
- Đào tạo và bàn giao.

Sau đó lấy giá từ bảng định mức để tạo báo giá mẫu.

---

## 3. File Excel trong demo này gồm những gì?

Trong thư mục demo có 2 file Excel:

- `DuLieu_Demo_AI_BaoGia.xlsx`: file đơn giản để dạy học viên và demo ra lệnh cho AI.
- `BaoGia_DichVuVietPhanMem_AnhLapTrinh.xlsx`: file báo giá đầy đủ hơn, dùng khi muốn làm bản chuyên nghiệp.

Khi dạy trên lớp, nên mở file:

> `DuLieu_Demo_AI_BaoGia.xlsx`

File này có 6 sheet:

- `01_Huong_Dan`: hướng dẫn cách dùng nhanh.
- `02_Dinh_Muc`: bảng định mức để AI lấy giá.
- `03_Nhu_Cau_Mau`: danh sách nhu cầu mẫu cho học viên thực hành.
- `04_Bao_Gia_Mau`: một báo giá mẫu đã tính sẵn.
- `05_Prompt_AI`: các câu lệnh mẫu để ra lệnh cho AI.
- `06_Bai_Tap`: bài tập thực hành cho học viên.

File `BaoGia_DichVuVietPhanMem_AnhLapTrinh.xlsx` có 4 phần chính:

### Phần 1: Báo giá mẫu

Sheet `01_BaoGia` là nơi tạo báo giá hoàn chỉnh.

Trong đó có:

- Thông tin khách hàng.
- Thông tin báo giá.
- Danh sách hạng mục.
- Số lượng.
- Đơn giá.
- Thành tiền.
- Tổng tiền.
- Tiến độ thanh toán.

Đây là phần có thể gửi cho khách hoặc dùng để trình bày demo.

### Phần 2: Bảng định mức

Sheet `02_DinhMuc` là phần quan trọng nhất.

Đây là bảng giá tham khảo cho từng loại công việc, ví dụ:

- Khảo sát yêu cầu.
- Viết tài liệu đặc tả.
- Thiết kế giao diện.
- Làm website.
- Làm web app.
- Làm CRM.
- Làm quản lý kho.
- Tích hợp Zalo, Google Sheet, phần mềm kế toán.
- Làm AI, OCR, chatbot.
- Triển khai server.
- Bảo trì hệ thống.

Mỗi hạng mục có 3 mức giá:

- Cơ bản.
- Tiêu chuẩn.
- Nâng cao.

Người mới chỉ cần hiểu:

- Dự án nhỏ thì chọn mức cơ bản.
- Dự án vừa thì chọn mức tiêu chuẩn.
- Dự án phức tạp thì chọn mức nâng cao.

### Phần 3: Gói mẫu

Sheet `03_GoiMau` giúp chọn nhanh theo ngân sách.

Có 4 gói:

- Starter: 30 - 80 triệu.
- Standard: 80 - 180 triệu.
- Professional: 180 - 450 triệu.
- Enterprise: 450 triệu - 1,2 tỷ.

Nếu học viên chưa biết chọn từng hạng mục, có thể bắt đầu từ gói mẫu.

### Phần 4: Điều khoản và ghi chú

Sheet `04_DieuKhoan` chứa các điều khoản cơ bản:

- Phạm vi báo giá.
- Tiến độ nghiệm thu.
- Thanh toán.
- Bảo hành.
- Bảo trì.
- Các ghi chú cần nói rõ trước khi làm.

Phần này giúp báo giá nhìn chuyên nghiệp hơn.

---

## 4. Công thức lập báo giá rất đơn giản

Một báo giá cơ bản chỉ cần công thức:

> Thành tiền = Số lượng x Đơn giá

Sau đó:

> Tổng tiền = Tổng tất cả thành tiền của các hạng mục

Nếu có VAT:

> Tổng thanh toán = Tổng tiền x 1,1

Nếu có chiết khấu:

> Tổng thanh toán = (Tổng tiền - Chiết khấu) x 1,1

Người mới không cần nhớ nhiều. Chỉ cần biết:

- Chọn hạng mục.
- Nhập số lượng.
- Nhập đơn giá theo định mức.
- Excel tự tính tổng.

---

## 5. Quy trình 5 bước để người không biết gì vẫn làm được báo giá

### Bước 1: Xác định loại dự án

Chọn một mô tả ngắn cho nhu cầu.

Ví dụ:

- Phần mềm quản lý bán hàng.
- Phần mềm quản lý kho.
- CRM chăm sóc khách hàng.
- Website công ty.
- Landing page bán hàng.
- Tool tự động hóa báo cáo.
- Chatbot hỏi đáp tài liệu nội bộ.

Không cần mô tả quá dài.

### Bước 2: Chọn nhóm hạng mục phù hợp

Ví dụ với phần mềm quản lý bán hàng, có thể chọn:

- Đăng nhập và phân quyền.
- Quản lý khách hàng.
- Quản lý đơn hàng.
- Dashboard.
- Báo cáo.
- Xuất Excel.
- Triển khai server.
- Đào tạo sử dụng.

Ví dụ với website công ty, có thể chọn:

- Thiết kế giao diện.
- Website công ty.
- Form liên hệ.
- Quản trị nội dung.
- Triển khai domain/server.

Ví dụ với tự động hóa báo cáo, có thể chọn:

- Kết nối Google Sheet/Excel.
- Xử lý dữ liệu.
- Tạo báo cáo tự động.
- Gửi email/Zalo theo lịch.
- Đào tạo và bàn giao.

### Bước 3: Chọn mức giá

Dùng nguyên tắc đơn giản:

- Cơ bản: nhu cầu đơn giản, ít màn hình, ít người dùng.
- Tiêu chuẩn: nhu cầu phổ biến, có nhiều chức năng quản lý.
- Nâng cao: có nhiều phòng ban, nhiều dữ liệu, nhiều tích hợp hoặc yêu cầu đặc biệt.

Nếu chưa chắc, chọn mức tiêu chuẩn.

Đây là mức dễ demo nhất vì không quá thấp và không quá cao.

### Bước 4: Tạo bảng báo giá

Bảng báo giá nên có các cột:

- STT.
- Nhóm.
- Hạng mục.
- Mô tả phạm vi.
- Đơn vị tính.
- Số lượng.
- Đơn giá.
- Thành tiền.
- Ghi chú.

Chỉ cần nhìn bảng là người đọc hiểu ngay tiền đến từ đâu.

### Bước 5: Thêm điều khoản cơ bản

Một báo giá chuyên nghiệp nên có thêm:

- Thời gian thực hiện dự kiến.
- Tiến độ thanh toán.
- Thời gian bảo hành.
- Những chi phí chưa bao gồm.
- Ghi chú nếu phát sinh ngoài phạm vi.

Không cần viết dài. Viết rõ là đủ.

---

## 6. Cách ra lệnh cho AI tạo báo giá

Khi đã có bảng định mức, ta có thể ra lệnh cho AI như sau:

```text
Bạn là trợ lý báo giá phần mềm.

Dựa vào bảng định mức có sẵn trong file Excel, hãy tạo báo giá cho nhu cầu sau:

Nhu cầu: Phần mềm quản lý bán hàng nội bộ cho doanh nghiệp nhỏ.

Yêu cầu:
- Chọn các hạng mục phù hợp từ bảng định mức.
- Ưu tiên mức giá tiêu chuẩn.
- Tạo bảng báo giá gồm: STT, nhóm, hạng mục, mô tả, đơn vị tính, số lượng, đơn giá, thành tiền, ghi chú.
- Tính tổng tiền.
- Đề xuất tiến độ thanh toán 40% - 40% - 20%.
- Viết phần ghi chú chuyên nghiệp, dễ hiểu.
- Không hỏi lại khách hàng trong bước này.
- Nếu thiếu thông tin, hãy tự giả định theo hướng dự án nội bộ quy mô nhỏ đến vừa.
```

Điểm quan trọng trong câu lệnh:

> Không hỏi lại khách hàng trong bước này.  
> Nếu thiếu thông tin, hãy tự giả định theo hướng dự án nội bộ quy mô nhỏ đến vừa.

Câu này giúp AI không dừng lại để hỏi, mà tự tạo báo giá mẫu.

---

## 6.1. Skill báo giá trong dự án

Trong dự án đã có sẵn skill:

> `skill_bao_gia_phan_mem`

File Excel chuẩn để học viên/giảng viên chỉnh định mức và mẫu báo giá là:

> `Mau_Chuan_Bao_Gia_Phan_Mem.xlsx`

Trong file này:

- `01_Dinh_Muc_Chuan`: bảng định mức chuẩn, sửa giá và hạng mục tại đây.
- `03_Bao_Gia_Mau`: mẫu báo giá chuẩn, kết quả xuất ra sẽ bám theo layout này.
- `00_Cau_Hinh`: thông tin đơn vị, VAT, tiến độ thanh toán, điều khoản.

Skill này dùng để:

- Đọc định mức báo giá có sẵn.
- Tự chọn hạng mục phù hợp theo nhu cầu.
- Không hỏi lại khi đang làm báo giá demo.
- Xuất báo giá ra file Excel.

Lệnh demo:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\tao_bao_gia.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx --ma-nhu-cau NC01 --muc-gia "tiêu chuẩn"
```

Kết quả sẽ nằm trong thư mục:

```text
outputs/bao_gia/
```

Khi muốn đổi nhu cầu, dùng:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\tao_bao_gia.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx --nhu-cau "Phần mềm quản lý kho đơn giản" --muc-gia "tiêu chuẩn"
```

Sau khi chỉnh file Excel chuẩn, có thể xuất JSON cho AI đọc:

```powershell
python -X utf8 .\skill_bao_gia_phan_mem\scripts\xuat_json_tu_template.py --template .\Mau_Chuan_Bao_Gia_Phan_Mem.xlsx
```

---

## 7. Mẫu lệnh ngắn hơn để demo trên lớp

Có thể dùng câu lệnh ngắn:

```text
Dựa vào bảng định mức trong file Excel, hãy lập báo giá mẫu cho phần mềm quản lý bán hàng nội bộ.
Chọn các hạng mục phù hợp, dùng mức giá tiêu chuẩn, tự giả định nếu thiếu thông tin.
Không hỏi lại.
Xuất kết quả thành bảng báo giá chuyên nghiệp, có tổng tiền, tiến độ thanh toán và ghi chú.
```

Đây là câu lệnh phù hợp để học viên mới thử ngay.

---

## 8. Ví dụ kết quả mong muốn

Nhu cầu:

> Làm phần mềm quản lý bán hàng nội bộ cho đội sale nhỏ.

AI nên chọn các hạng mục như:

| STT | Hạng mục | Lý do chọn |
|---|---|---|
| 1 | Khảo sát yêu cầu | Để xác định phạm vi ban đầu |
| 2 | Đặc tả chức năng | Để thống nhất cách làm |
| 3 | Đăng nhập và phân quyền | Hệ thống nội bộ cần phân quyền người dùng |
| 4 | CRM mini | Quản lý khách hàng và lịch sử chăm sóc |
| 5 | Quản lý báo giá hoặc đơn hàng | Phù hợp nghiệp vụ bán hàng |
| 6 | Dashboard | Xem nhanh doanh thu, trạng thái, KPI |
| 7 | Báo cáo và xuất Excel | Phục vụ quản lý |
| 8 | Triển khai server | Đưa hệ thống lên môi trường sử dụng |
| 9 | Đào tạo và bàn giao | Giúp nhân sự biết cách vận hành |

Nhìn vào đây, học viên hiểu ngay:

> AI không tự bịa lung tung. AI đang chọn từ bộ định mức đã chuẩn bị sẵn.

---

## 9. Cách giải thích cho học viên

Bạn có thể nói với học viên như sau:

> Trước đây muốn làm báo giá phần mềm thì phải có kinh nghiệm, phải biết kỹ thuật, phải nhớ nhiều mức giá.
>
> Nhưng bây giờ mình chuẩn hóa trước thành một bảng định mức.  
> Sau đó mình chỉ cần mô tả nhu cầu bằng ngôn ngữ bình thường.  
> AI sẽ dựa vào bảng định mức để chọn hạng mục, tính tiền và trình bày thành báo giá.
>
> Như vậy, người mới không cần biết code vẫn có thể tạo báo giá mẫu.  
> Người có kinh nghiệm thì dùng AI để làm nhanh hơn, đỡ mất thời gian lặp lại.

---

## 10. Nguyên tắc để AI báo giá tốt

Muốn AI báo giá tốt, câu lệnh cần có 5 phần:

### 1. Vai trò của AI

Ví dụ:

```text
Bạn là trợ lý báo giá phần mềm.
```

### 2. Nguồn dữ liệu

Ví dụ:

```text
Dựa vào bảng định mức có sẵn trong file Excel.
```

### 3. Nhu cầu cần báo giá

Ví dụ:

```text
Nhu cầu: Phần mềm quản lý kho cho doanh nghiệp nhỏ.
```

### 4. Cách chọn giá

Ví dụ:

```text
Ưu tiên mức giá tiêu chuẩn. Nếu thiếu thông tin, tự giả định theo quy mô nhỏ đến vừa.
```

### 5. Đầu ra mong muốn

Ví dụ:

```text
Xuất kết quả thành bảng báo giá, có tổng tiền, tiến độ thanh toán và ghi chú.
```

Chỉ cần đủ 5 phần này, AI sẽ làm việc rõ hơn rất nhiều.

---

## 11. Bài tập cho học viên

Học viên thử ra lệnh cho AI tạo báo giá cho 3 nhu cầu sau:

### Bài 1

```text
Lập báo giá mẫu cho website công ty có trang giới thiệu, dịch vụ, tin tức và form liên hệ.
```

### Bài 2

```text
Lập báo giá mẫu cho phần mềm quản lý kho đơn giản, có nhập kho, xuất kho, tồn kho và báo cáo Excel.
```

### Bài 3

```text
Lập báo giá mẫu cho hệ thống tự động lấy dữ liệu từ Google Sheet, xử lý báo cáo và gửi email định kỳ.
```

Yêu cầu chung:

- Dùng định mức có sẵn.
- Ưu tiên mức giá tiêu chuẩn.
- Không hỏi lại.
- Tự giả định nếu thiếu thông tin.
- Kết quả phải có bảng báo giá và tổng tiền.

---

## 12. Kết luận

Thông điệp chính của bài demo:

> AI không thay thế tư duy báo giá.  
> AI giúp biến bảng định mức có sẵn thành báo giá nhanh, rõ ràng và chuyên nghiệp.

Khi đã có định mức, người mới có thể làm theo khung.

Khi đã có AI, người có kinh nghiệm có thể ra lệnh để AI làm nhanh phần trình bày, tính toán và soạn nội dung.

Việc quan trọng nhất là:

> Chuẩn hóa dữ liệu đầu vào trước.  
> Sau đó AI mới báo giá tốt được.
