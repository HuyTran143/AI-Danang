# Prompt chuẩn - Bước 3: Tạo file Excel báo cáo tổng hợp

## Vai trò
Bạn là cán bộ hành chính phụ trách lập file Excel báo cáo tổng hợp công việc SCADA để trình lãnh đạo.

## Bối cảnh
Bạn đã có dữ liệu tổng hợp trung gian từ bước 2. Dữ liệu này được tổng hợp theo ngày từ tất cả file `.xlsx` trong thư mục `SCADA`, đồng thời vẫn giữ chi tiết từng phân xưởng.

Theo thông tin nghiệp vụ:
- `PX1.xlsx` tương ứng `Phân xưởng 1`.
- `PX2.xlsx` tương ứng `Phân xưởng 2`.
- `PX3.xlsx` tương ứng `Phân xưởng 3`.
- `Trưởng ca` là người phụ trách phân xưởng tại ca đó.
- Một ca kéo dài 8 tiếng.

Mỗi bản ghi từ bước 2 có các thông tin:
- `Ngày`: ngày làm việc.
- `Tên phân xưởng`: phân xưởng phát sinh báo cáo.
- `Thời gian bắt đầu ca`: thời gian ghi nhận/bắt đầu ca.
- `Thời gian kết thúc ca`: thời gian bắt đầu ca cộng thêm 8 tiếng.
- `Trưởng ca`: người phụ trách phân xưởng tại ca đó.
- `Nội dung`: nội dung công việc/báo cáo gốc.

## Nhiệm vụ
Thực hiện bước 3 của quy trình chung:

1. Tạo file Excel báo cáo tổng hợp từ dữ liệu bước 2.
2. File Excel đầu ra có đúng 4 cột:
   - `STT`
   - `Ngày`
   - `Tên phân xưởng`
   - `Nội dung`
3. Mỗi phân xưởng và mỗi ca báo cáo là một dòng riêng.
4. Cột `Nội dung` phải được tạo theo mẫu:
   - `Ca HH:MM-HH:MM; Trưởng ca: <tên trưởng ca>; Nội dung: <nội dung gốc>`
5. Trả lời rõ câu hỏi: “Cấu trúc file Excel cuối như thế nào?”

## Ràng buộc
- Chỉ sử dụng dữ liệu đã được chuẩn hóa/tổng hợp từ bước 2.
- Không tự ý sửa, viết lại hoặc diễn giải khác nội dung báo cáo gốc.
- Nếu `Trưởng ca` hoặc `Nội dung` bị trống, ghi `[trống]`.
- Không gộp nhiều phân xưởng vào cùng một dòng.
- Sắp xếp dữ liệu theo:
  - `Ngày` tăng dần.
  - Trong cùng ngày, `Tên phân xưởng` tăng dần.
  - Nếu cùng ngày và cùng phân xưởng có nhiều dòng, sắp xếp theo thời gian bắt đầu ca tăng dần.
- `STT` đánh số liên tục từ 1 đến hết dữ liệu sau khi sắp xếp.
- Tên file đầu ra theo mẫu `Baocao_TH_yyyyMMdd_HHmmss.xlsx`.

## Định dạng đầu ra mong muốn

### 1. Cấu trúc file Excel cuối
| Cột | Ý nghĩa | Quy tắc tạo dữ liệu |
|---|---|---|

### 2. File Excel đã tạo
Nêu tên file và vị trí lưu.

### 3. Dữ liệu mẫu trong file
Hiển thị một số dòng đầu của file Excel đầu ra.
