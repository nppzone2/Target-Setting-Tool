# Cài đặt máy chủ đăng nhập & đồng bộ (Google Sheet + Apps Script)

Làm 1 lần, khoảng 10 phút. Toàn bộ tài khoản và số Adjust nằm trong Google Sheet của Admin; repo GitHub không chứa số liệu.

## 1. Tạo Google Sheet và dán code
1. Vào https://sheets.new (đăng nhập tài khoản Google của Admin), đặt tên ví dụ **Target Setting – Server**.
2. Menu **Tiện ích mở rộng → Apps Script**.
3. Xoá nội dung có sẵn trong `Code.gs`, dán toàn bộ nội dung file `server/Code.gs` của repo, bấm **Lưu**.
4. Ở thanh chọn hàm, chọn **setup** → **Chạy**. Lần đầu Google hỏi cấp quyền: chọn tài khoản → *Nâng cao* → *Đi tới (không an toàn)* → *Cho phép*.
   Sheet sẽ có 4 tab: `Users`, `Snapshots`, `Adjust`, `Log`, kèm 3 tài khoản mẫu.

## 2. Triển khai Web app
1. **Triển khai → Tùy chọn triển khai mới** → biểu tượng bánh răng → **Ứng dụng web**.
2. *Thực thi với tư cách*: **Tôi**. *Người có quyền truy cập*: **Bất kỳ ai**.
3. Bấm **Triển khai**, sao chép **URL ứng dụng web** (dạng `https://script.google.com/macros/s/…/exec`).
4. Gửi URL này cho người phụ trách repo để ghi vào `assets/config.js` (hoặc tự dán vào ô *Link máy chủ* trong phần Thiết lập của tool).

Mỗi lần sửa `Code.gs`: **Triển khai → Quản lý bản triển khai → Chỉnh sửa → Phiên bản mới → Triển khai** (giữ nguyên URL).

## 3. Quản lý tài khoản (tab `Users`)
| Username | Password | Role | Area | Name | Active |
|---|---|---|---|---|---|
| admin | … | ADMIN | | Tên Admin | TRUE |
| rcm.zone2 | … | RCM | | RCM HCM Zone 2 | TRUE |
| asm.hcm3 | … | ASM | HCM 3 | ASM HCM 3 | TRUE |

- **Đổi ngay mật khẩu mẫu** `DoiMatKhau@2027`.
- `Area` của ASM ghi đúng tên Area như trong file Target (nhiều Area cách nhau dấu phẩy).
- Khoá tài khoản: đặt `Active` = `FALSE`.
- Sheet chỉ Admin xem được; không chia sẻ Sheet này cho RCM/ASM.

## 4. Quyền theo vai trò
| Vai trò | Thẻ xem được | Được Adjust |
|---|---|---|
| ADMIN | Raw Data, Target Area, Target Distributor | Mọi cấp; Phát hành tháng; xem Lịch sử Adjust |
| RCM | Target Area, Target Distributor | Area và NPP |
| ASM | Target Distributor (chỉ Area phụ trách) | NPP trong Area phụ trách |

Máy chủ tự chặn Adjust ngoài phạm vi (ASM sửa Area khác hoặc cấp Area đều bị bỏ qua).

## 5. Quy trình hằng tháng
1. Admin nạp file ở thẻ Raw Data, kiểm tra số, bấm **Phát hành tháng này**.
2. RCM/ASM mở link tool → **Đăng nhập** → chọn tháng → Adjust → **Đồng bộ**.
3. Admin bấm **Đồng bộ** để kéo Adjust mới nhất về cột Adjust; **Lịch sử Adjust** cho biết ai sửa ô nào, lúc nào.
4. Sửa số liệu gốc thì Phát hành lại; Adjust trên máy chủ được giữ nguyên.
