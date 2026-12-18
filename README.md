# Biên bản coi kiểm tra

Công cụ web miễn phí giúp giáo viên điều hành kỳ kiểm tra tạo nhanh bộ biên bản Word:

- Bảng 1: Bảng phân công và tình hình giáo viên coi kiểm tra (khổ ngang, 1 trang)
- Sơ đồ đánh số báo danh – chỗ ngồi thí sinh
- Bảng 2: Biên bản nhận túi đề kiểm tra và hồ sơ phòng thi
- Bảng 3: Biên bản thu bài kiểm tra tại phòng hội đồng
- Danh sách học sinh hòa nhập theo khối (nếu tải file danh sách)

**Dùng ngay:** https://thuyetdung-dev.github.io/bien-ban-coi-kiem-tra/

## Cách dùng

1. Tải file Excel phân công coi kiểm tra toàn trường (có cột Họ và tên, Bộ môn, các buổi Sáng/Chiều; ô "ĐH-GS" đánh dấu người điều hành). Chưa có file thì tải [file mẫu](mau/PCCT_mau.xlsx) để xem cấu trúc.
2. Chọn tên giáo viên điều hành hoặc chọn ngày, rồi chọn buổi.
3. Nhập môn thi và giờ làm bài. Số phòng thi và sĩ số từng phòng của khối được điền sẵn theo danh sách số lượng học sinh từng phòng (khối 10: 33 phòng, khối 11: 25 phòng, khối 12: 27 phòng); các ca môn lựa chọn khối 12 được đánh dấu sẵn phòng có thi và sĩ số. Chỉnh lại nếu cần.
   Giáo viên nào đã báo nhờ gác thay thì nhập ngay ở bước 3, mục "Giáo viên đã báo nhờ gác thay", trước khi phân công.
4. Bấm "Phân công tự động", sửa lại nhiệm vụ nếu muốn. Trang tự báo phòng còn thiếu hoặc bị trùng. Ai báo gấp vào buổi thi (cùng tổ, tổ khác hay người ngoài file) thì gõ tên người gác ở cột "Người gác thay"; biên bản ghi tên người gác, kèm dòng "(thay …)".
5. Tải file Word cho từng môn hoặc tải tất cả (.zip).

**Đổi máy (tối nhập ở máy bàn, sáng dùng laptop):** ở bước 3 hoặc bước 5 bấm "Lấy link mang sang máy khác", gửi link qua Zalo hoặc email cho chính mình, rồi mở link đó trên máy kia. Link chứa dữ liệu đã nhập của buổi (người gác thay, thư ký, môn thi, sĩ số, bốc thăm, học sinh vắng); không có máy chủ nào lưu dữ liệu.

Mọi file được xử lý ngay trên máy người dùng, không gửi lên máy chủ nào. Trang nhớ lựa chọn lần trước (môn, số phòng, người điều hành) ngay trên trình duyệt; nút "Xóa dữ liệu đã lưu" ở cuối trang để làm lại từ đầu.

## Cấu trúc thư mục

| Tệp | Nội dung |
| --- | --- |
| `index.html` | Khung trang |
| `assets/css/app.css` | Giao diện (sáng/tối, điện thoại) |
| `assets/js/core.js` | Đọc file Excel, phân công, tạo file Word |
| `assets/js/app.js` | Các bước trên trang |
| `assets/vendor/` | Thư viện đọc Excel, tạo Word, nén zip (kèm sẵn, không cần mạng ngoài) |
| `du-lieu/so-phong-thi-CK1-2026-2027.js` | Số phòng thi, sĩ số từng phòng của từng khối và các môn lựa chọn khối 12 (kỳ sau chỉ sửa số trong tệp này) |
| `du-lieu/SL_HS_phong_thi_CK1_2026-2027.pdf` | Bản gốc danh sách số lượng học sinh từng phòng |
| `mau/` | File mẫu với tên giả |

Trang là tệp tĩnh, chạy trên GitHub Pages, không cần cài đặt.

Tác giả: Hồ Thuyết Dũng – Tổ Toán, Trường THPT Phan Đăng Lưu, TP. Hồ Chí Minh.
