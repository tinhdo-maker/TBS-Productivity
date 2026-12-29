# TBS Productivity — bản thô

App desktop theo dõi productivity của Putter trong Trouble Shoot. Giao diện dùng tông navy/cam theo mẫu IntraCity. Dữ liệu lịch sử lưu trong SQLite cục bộ trên từng máy.

## Trong bản này

- Mở Chrome profile riêng bằng Playwright để đăng nhập WMS và chọn kho.
- Mỗi giờ ở phút `:05`, export Rack Transfer Order cho giờ vừa kết thúc. Có nút **Kéo giờ trước** để chạy thủ công.
- Report Center lọc theo `Create Time`, còn productivity chia theo `Last Operate Time`. Vì vậy app tìm task được tạo từ 00:00 đến hết giờ cần lấy rồi mới chia dòng theo `Last Operate Time`.
- Lần đồng bộ đầu trong ngày sẽ rà lại từ 00:00 để sửa cả những khung giờ đã tải trước đó; các lần sau chỉ lưu khung `Last Operate Time` vừa đóng.
- Nút đăng nhập đổi thành **Đã đăng nhập** khi nhận được session WMS và kho đang chọn.
- Bảng giờ chỉ hiện các khung đã tải, gần nhất trước; có bộ lọc để chọn một khung giờ.
- Ghép `Last Operator` với `Actual Qty`; giờ thao tác lấy từ `Last Operate Time`.
- Tính Items/giờ theo khoảng thời gian đo được. Task kéo qua ranh giới giờ được chia theo phần giao nhau với từng giờ; ví dụ 02:50–03:05 tính 10 phút ở 02:00 và 5 phút ở 03:00.
- Hiện `—` nếu không có khoảng thời gian đo được (ví dụ chỉ có một mốc thời gian).
- Tra cứu một hoặc nhiều Ops ID/email theo khoảng ngày giờ; chọn ngày và giờ riêng bằng dropdown, giờ cuối được tính trọn vẹn.
- Khi Search gặp khung giờ chưa có trong máy, app tự export raw từ WMS cho khoảng đã chọn, lưu các giờ còn thiếu rồi mới tính kết quả. Cần đăng nhập WMS khi có giờ chưa tải.
- Bảng tra cứu có bộ lọc `Trung bình` hoặc `Từng giờ`, hiển thị lần lượt số tổng giai đoạn hoặc từng khung giờ.
- Cột thời gian làm việc trong bảng tra cứu dùng nhãn `Working Hour`.
- Có thể bấm email Putter để copy.
- Nút **Ops trả reverse**, nhắc lúc 07:00, 13:00, 22:00. Bỏ qua nhắc sẽ xóa list cũ và trở về toàn bộ operator.
- Danh sách giám sát nhận Ops ID hoặc email; Ops ID được tra trong WMS theo kho đã chọn.
- Kiểm tra GitHub Releases khi khởi động và báo khi có tag mới hơn.
- Nút **Import Excel** nạp thủ công file `.xlsx` Rack Transfer Order đã export từ WMS vào dữ liệu cục bộ; app đọc `WHS`, `Task ID`, `Actual Qty`, `Last Operator` và `Last Operate Time`.

## Quy tắc tính bản thô

Items được cộng theo `Last Operate Time`. Thời gian đo lấy theo khoảng đầu–cuối của các dòng operator trong một giờ, cộng với khoảng đầu–cuối của từng Task ID; các khoảng chồng nhau được gộp để không đếm hai lần. Mỗi khoảng bị cắt ở ranh giới giờ. Đây là quy tắc có thể chỉnh sau khi bạn xem bản chạy.

Tổng của một giai đoạn được tính `tổng Items / tổng thời gian đo được`. Các giờ không đủ mốc thời gian hiện `—` và không đóng góp thời gian vào phép chia.

## Chạy từ source trên Windows

Yêu cầu Python 3.11+ và Google Chrome đã cài trên máy.

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python app.py
```

Chọn **Đăng nhập WMS**, đăng nhập/chọn kho trong cửa sổ Chrome riêng rồi quay lại app. Profile Chrome của app tách biệt với Chrome cá nhân; app không lưu mật khẩu vào source hoặc SQLite.

## Đóng gói EXE bằng GitHub Actions

1. Giải nén gói source rồi upload các file vào repo `tinhdo-maker/TBS-Productivity`.
2. Push lên `main` để GitHub Actions build thử và lưu `.exe` trong **Actions → Artifacts**.
3. Khi muốn phát hành, tạo tag dạng `v0.2.8` hoặc version mới hơn và push tag. Workflow sẽ build `.exe` và đính kèm vào GitHub Release.
4. Khi cập nhật `APP_VERSION` trong `app.py`, tạo tag release cùng số version đó để thông báo cập nhật khớp.

## Cần xác nhận khi thử với WMS

Các endpoint đã được nối theo request bạn cung cấp. Tôi chưa chạy request trên tài khoản WMS của bạn. Payload của task export và API tra Ops ID có sẵn; tên field chứa link download trong `search_export_task` có thể khác theo response WMS thực tế. Nếu lần chạy đầu báo chưa tìm thấy file, mở **Report Center** trong Chrome để kiểm tra task, rồi gửi phần Response của `search_export_task` đã che cookie và URL ký tải; khi đó có thể chỉnh parser chính xác.

Không đưa cookie, `x-csrftoken`, link download có chữ ký hoặc file có dữ liệu nhân viên lên GitHub.
