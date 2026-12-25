# Phiếu tính giá căn hộ Monrei Saigon

Web tính giá bằng chính công thức trong file PTG Excel của CĐT, đọc giỏ hàng Google Sheet mỗi 30 giây.

## Cập nhật file PTG (làm được trên điện thoại)
1. Mở thư mục `ptg` của repo này trên GitHub.
2. Bấm **Add file → Upload files**, chọn file PTG mới (.xlsx hoặc .xlsm), bấm **Commit changes**.
3. Đợi khoảng 1 phút rồi tải lại trang web.

Tên file phải có chữ **A1** hoặc **A3** đứng tách riêng (ví dụ `PTG_Monrei_A1_28-11-2026.xlsm`). Cùng 1 tòa có nhiều file thì web dùng file được tải lên gần nhất. Nếu sau này mở bán tòa A2: thêm file PTG có chữ A2 là web tự nhận.

Web tìm sheet theo tên (`VAY MB`, `TIẾN ĐỘ 18 THÁNG` / `TIẾN ĐỘ CHUẨN`, `THANH TOÁN SỚM 50%`, `KÝ QUỸ`) và tìm ô theo nhãn. Ảnh phiếu lấy đúng vùng in (Print Area). Mức ưu đãi "Không nhận bảo lãnh" và "Tặng 5 chỉ vàng" lấy từ sheet `Data`.

## Khi CĐT ra CSBH mới
Đổi `CSBH_DATE` trong `index.html` (ngày ghi trên phiếu, file PTG của CĐT để trống chỗ này).

## Giỏ hàng
Khai báo ở `SOURCE` trong `index.html`. File phải để quyền **Bất kỳ ai có đường liên kết – Người xem**.
- Mỗi phương thức dùng đúng cột giá của nó: HTLS → vay MB, TT chuẩn 18T → tiến độ chuẩn, TT sớm 50% → thanh toán sớm. Phiếu ký quỹ chọn cột giá trên web.
- Bỏ dòng ẩn, căn tô **đỏ** và căn có tên ở cột "ĐẠI LÝ BÁN MỚI" (đã bán).
- Tên đại lý (cột "ĐẠI LÝ CODE BAN ĐẦU") chỉ hiện trên web, không ghi lên phiếu.

## Khác với file PTG gốc
- Màu vàng cam của CĐT đổi sang xanh Monrei, các số quan trọng phóng to (ảnh, PDF, Excel; hàm `restyle` trong `ptg.js`).
- Ngày đặt cọc ở mọi phiếu theo ngày chọn trên web (file A3 tiến độ chuẩn gõ cứng 30/12/2026).
- "Đợt 16" ghi 2 lần ở file A3: đợt sau được sửa thành Đợt 17.

## Các file
- `index.html` – giao diện, lọc căn, tải ảnh / PDF / Excel.
- `ptg.js` – đọc file PTG và tính bằng HyperFormula (GPLv3).
- `gio.js` – đọc giỏ hàng Google Sheet.

Mỗi lần sửa web, đổi `VERSION` trong `index.html` (và `?v=` sau `ptg.js`, `gio.js`) để điện thoại đang mở tự tải bản mới.
