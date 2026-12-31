# Target Setting Tool – Chia Target Area & Distributor (top-down)

Chia Target tháng M từ Region xuống Area và từ Area xuống Distributor (NPP) theo tỷ trọng Sale Out 3 tháng gần nhất, có tách riêng Company/Office (CP + Ecom). Tool chạy hoàn toàn trên trình duyệt: file Excel được đọc tại máy người dùng, không tải lên server và không lưu trong repo.

Link: https://nppzone2.github.io/Target-Setting-Tool/area-distributor/

## Dữ liệu đầu vào

| File | Nguồn | Cột cần có |
|---|---|---|
| Target Region (tháng M) | TargetAreaSys / Target by Area | `Item_Code` × `<Area>\nSystem_Target` (hoặc `Final_Target`); hoặc `ShortCode` + `Target (Case)` |
| Target M-1 theo Distributor | TargetDistributor | `Area`, `Distributor_Name`, `ShortCode`, `calendar_month`, `Target (Case)`, `Target (Htls)` |
| Sale Out by Segment | DIP Power BI | `Area_Name`, `Seller_Name`, `Outlet_Name`, `Outlet_Segment`, `OrderMonth`, `ShortCode`, `Quantity` |
| CP / Ecom (tuỳ chọn) | Tự nhập hoặc template của tool | `NPP` (hoặc `Distributor_Name`), `ShortCode`, `CP`, `Ecom` |
| MONT (tuỳ chọn) | Forecast target outlet MONT | Sheet theo outlet: `Code`, `Mã NPP (Final Supplier…)`, các cột SKU (hl), `Tổng (hl)` |
| Target Area (tuỳ chọn) | TargetArea Upload | `Item_Code` × `<Area>\nFinal_Target` – nạp ở thẻ Raw Data, nguồn thay thế cho thẻ Target Distributor |

## Tháng chia và lưu source theo tháng
- Chọn **Tháng M** ở thẻ 1. Raw Data (nếu chưa chọn, tool lấy tháng kế tiếp của file Target M-1). M-1 = tháng trước M; L3M = 3 tháng đủ dữ liệu gần nhất trong file Sale Out trước M-1; LY = cùng tháng M năm trước. Tool báo nếu file Target M-1 không đúng tháng M-1.
- Mỗi tháng tự lưu: các file đã nạp, số CP/Ecom, Adjust Area và NPP, thiết lập. Bảng "Tháng chia Target" liệt kê các tháng đã lưu, bấm **Mở** để quay lại hoặc **Xoá** để xoá.
- Dữ liệu lưu trong trình duyệt (IndexedDB) của máy đang dùng, không đưa lên GitHub. Đổi máy, đổi trình duyệt hoặc xoá dữ liệu duyệt web thì cần nạp lại file.

## Luồng chia

```
Target Region − (CP + Ecom + MONT)     → phần chia cho Area
Area:  Split + Adjust (+/-) = Target GT;   Target Area tổng = Final + CP + Ecom + MONT của NPP trong Area
NPP:   Split + Adjust (+/-) = Target GT;   Target NPP tổng  = Final + CP + Ecom + MONT của NPP
```

**1. Raw Data**: chọn tháng, nạp file và nhập CP và Ecom theo NPP × ShortCode (Case), hoặc nạp file, hoặc điền nhanh theo Sale Out BQ 3 tháng (CP = outlet segment Company/Office, Ecom = outlet có tên chứa Shopee/Lazada).

**2. Target Area**
- Target Region từng SKU trừ tổng CP + Ecom, phần còn lại chia cho Area theo tỷ trọng Sale Out BQ L3M đã loại segment Company/Office.
- Area có Target input = 0 cho SKU đó không nhận phân bổ.
- Không có Sale Out L3M: chia theo tỷ trọng Target M-1; không có tiếp thì theo số Target input.
- Cột Adjust là số cộng/trừ; tổng Adjust từng SKU = 0 thì tổng Target Area khớp Target Region.

**MONT**: nạp file Forecast MONT (hl theo outlet). Tool cộng theo NPP × SKU, đổi sang Case bằng HL/Case của file Target M-1, gộp NPP theo thiết lập (P468>P449) và đổi mã SKU (mặc định TSD20>TSD). SB (Strongbow gộp) được tách theo tỷ trọng Target Region của các SKU Strongbow; SKU có MONT lớn hơn Target Region được quy về đúng số Region. Tỷ trọng chia loại segment Company/Office và outlet MONT (mặc định, tránh trùng khi cộng MONT; có thể tắt trong Thiết lập). SKU không còn Sale Out sau khi loại thì chia theo tỷ trọng tổng Sale Out của Area. Outlet Company/Office thuộc MONT (vd Icool DC) được tính vào MONT, không vào CP. Nút **Khớp Target Area tổng theo máy chủ** tính lại Adjust Area để Target Area tổng bằng bản đã phát hành + Adjust đồng bộ gần nhất.

**3. Target Distributor** – nguồn Target Area:
1. Cột Target GT ở thẻ Target Area.
2. File Target Area bên ngoài (tool tự trừ CP + Ecom của các NPP trong Area).

- Chỉ NPP có Target M-1 > 0 trong Area mới nhận phần chia.
- Tỷ trọng = Sale Out BQ L3M của NPP theo SKU (đã loại Company/Office); không có thì theo Target M-1, sau đó theo tổng Sale Out NPP.
- Sau khi chia, CP + Ecom được cộng thẳng vào NPP được chỉ định.
- NPP đã dừng có thể gộp vào NPP nhận (thiết lập `P468>P449`).

**Theo dõi khi Adjust**
- Thanh **Total Target** cố định phía trên thẻ Area / Distributor: tổng và từng Area (hoặc từng NPP), cập nhật ngay khi Adjust. Tổng Adjust chưa về 0 thì ô tổng chuyển đỏ.
- Bảng chi tiết có dòng tổng cho từng SKU (thẻ Area) hoặc từng Area × SKU (thẻ Distributor); dòng có tổng Adjust ≠ 0 tô đỏ.
- Bộ lọc: Area, SKU (thẻ Area); Area, Distributor, SKU (thẻ Distributor).
- File Excel có nhiều sheet: tool tự tìm sheet đúng định dạng; nếu không nhận được, thông báo lỗi kèm dòng tiêu đề tìm thấy.

Cột growth (M vs M-1, M vs L3M, M vs LY) so sánh Target tổng (gồm CP + Ecom) với Target M-1 và Sale Out đầy đủ. HL/Case lấy từ file Target M-1; SKU không có thì giả định 0,0792 (Strongbow 0,0768).

## Đăng nhập & đồng bộ (RCM / ASM)
- Máy chủ: Google Sheet + Apps Script (`server/Code.gs`), cài đặt theo `server/HUONG_DAN.md`; link máy chủ ghi ở `assets/config.js`.
- ADMIN: dùng tool như bình thường, bấm **Phát hành tháng này** để RCM/ASM xem; **Đồng bộ** để kéo Adjust của mọi người về; **Lịch sử Adjust** xem ai sửa gì.
- RCM: thấy thẻ Target Area và Target Distributor, Adjust cả 2 cấp. ASM: chỉ thẻ Target Distributor của Area phụ trách, Adjust cấp NPP.
- Bấm **Đồng bộ** chỉ gửi các ô vừa sửa, nên không ghi đè số người khác đã sửa; số sau đồng bộ nằm ở cột Adjust.

## Xuất Excel
Nút **Xuất Excel** có 3 lựa chọn, file nào cũng có sheet Tổng quan và Chi tiết riêng, tính bằng công thức (sửa ô Adjust màu vàng ở sheet ChiTiet thì Target GT, Target tổng, tỷ lệ và sheet TongQuan tự nhảy số), định dạng màu như trên web:
- **Xuất Area**: `TongQuan_Area`, `ChiTiet_Area`, `KiemTra_SKU` (tổng Target Area theo SKU so với Target Region).
- **Xuất Distributor**: `TongQuan_Area`, `TongQuan_NPP` (có dòng Tổng Area), `ChiTiet_NPP`, `KiemTra_AreaSKU` (tổng NPP so với Target GT Area).
- **Xuất toàn bộ**: cả 2 bộ trên + `Area_Upload` (Final_Target theo công thức), `Company_Office_MONT`, `Thong_tin`.

## Cấu trúc
```
index.html            Giao diện
assets/engine.js      Logic chia target (không phụ thuộc giao diện)
assets/app.js         Đọc file, hiển thị, nhập CP/Ecom, Adjust, xuất Excel (SheetJS)
assets/style.css      Giao diện tone Heineken / EverGreen 2030
```

Developed by Ta Thi Thu Minh


## 4. Target Outlet

- Chia Target NPP xuống outlet theo từng kênh: GT (Target GT), MONT (theo file MONT từng outlet), Ecom (outlet Shopee/Lazada), CP (outlet Company/Office còn lại), trọng số là Sale Out L3M của outlet.
- Outlet có Target TIP (file "Target TIP outlet" ở thẻ 1, cột tháng dạng 202701) được chia trước, tách SKU theo cơ cấu L3M của chính outlet; outlet chưa có lịch sử mua hàng dùng cơ cấu hot SKU của NPP (Thiết lập → Hot SKU). Phần GT còn lại chia cho các outlet khác.
- CP không chia xuống outlet: số CP của mỗi NPP × SKU để tổng ở mã CP_Tong. Outlet TIP nhận đúng số TIP.
- File Relationship MDM (tuỳ chọn): outlet VOS (outlet con lấy hàng qua SubD) không được chia số, vì Sale Out của SubD cha đã gồm phần này.
- Adjust cấp outlet (+/-), tổng Adjust của mỗi NPP × SKU phải về 0. Admin, RCM, ASM (Area của mình) đều chỉnh và Đồng bộ được.
- Máy chủ cần bản `server/Code.gs` mới (cấp Adjust OUTLET, lọc dữ liệu outlet theo Area của ASM).
