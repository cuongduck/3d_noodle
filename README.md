# Mô phỏng 3D dây chuyền sản xuất mì gói

Mô hình 3D (HTML + Three.js r160) cho từng khu vực của dây chuyền mì gói. Ngoài hình học thiết bị còn có tính toán kỹ thuật theo số liệu thật của nhà máy: lưu lượng hơi, chỉ số hồ hóa, mặt cắt kiểu SolidWorks.

## Cách xem

Mở `index.html`. Đây là **trang menu**:

- Menu bên trái liệt kê 9 khu vực theo thứ tự dòng sản phẩm. Khu nào đã có mô hình thì bấm được.
- Khu có nhiều phiên bản (vd **Hấp**: 1 tầng 31 m / 1 tầng rút gọn / 3 tầng 11,15 m) có **thanh chuyển phiên bản** ngay phía trên mô hình.
- Mở thẳng một phiên bản bằng link: `index.html#hap-3tang`, `index.html#hap-1tang`, `index.html#hap-1tang-rutgon`, `index.html#chien-v1`.
- Nút **⤢ Mở tab mới**: xem mô hình toàn màn hình. Phím **M**: ẩn / hiện menu.

Mô hình tải Three.js từ CDN jsdelivr, nên **lần đầu mở cần có Internet**.

## Cấu trúc thư mục

```
index.html                         ← trang menu (sửa mảng DANH_MUC để thêm khu / phiên bản)
khu_05_buong_hap/
  buong_hap_mi_3d_v8.html          ← Hấp 1 tầng HUARE Line 5, 31 m (tỷ lệ thật)
  buong_hap_mi_3d_v8_rutgon.html   ← Hấp 1 tầng, hình rút gọn 1/3 chiều dài
  buong_hap_3tang_3d_v1.html       ← Hấp 3 tầng có lưới đè, 11,15 m
khu_08_chien/
  chao_chien_3d_v1.html            ← Chảo chiên 17 m: lam dầu, xích chén, bồn trao đổi nhiệt xoắn ốc, ống khói
  Tinh_luu_luong_hoi_chao_chien.xlsx ← File Excel tính lưu lượng hơi lý thuyết (sửa ô vàng ở sheet NhapLieu)
  tao_excel_hoi.py                 ← Script Python tạo lại file Excel trên
```

Mỗi mô hình là **1 file HTML độc lập**. Mọi thông số nằm trong khối cấu hình `CH` ở đầu file; muốn làm cho máy khác thì chỉ sửa khối này.

## Thêm khu vực / phiên bản mới

1. Chép file HTML vào thư mục `khu_XX_ten_khu/`.
2. Mở `index.html`, tìm mảng `DANH_MUC`, thêm một dòng vào `banList` của khu đó:
   ```js
   { ma: 'hap-3tang-v2', ten: '3 tầng · bản 2', moTa: 'Mô tả ngắn', file: 'khu_05_buong_hap/ten_file.html' }
   ```
   Đổi `trangThai` của khu thành `'xong'` nếu đây là mô hình đầu tiên của khu.

## Đưa lên web

- **GitHub Pages:** Settings → Pages → Source: *Deploy from a branch* → chọn nhánh `main`, thư mục `/ (root)` → Save. Khoảng 1 phút sau web có tại `https://cuongduck.github.io/3d_noodle/`.
  Lưu ý: repo **public** thì ai có link cũng xem được. Nếu đây là dữ liệu nội bộ, dùng cách dưới.
- **Server nội bộ (Apache / Docker có sẵn):** chép nguyên thư mục vào `htdocs/3d_noodle/`, mở `http://<ip-server>/3d_noodle/`.
- **Xem nhanh trên máy:** trong thư mục repo chạy `python -m http.server 8000`, mở `http://localhost:8000`.

## Tài liệu chi tiết

Thông số, số đo bản vẽ, công thức và nhật ký phiên bản của từng khu nằm trong Project Claude "Mô Phỏng 3D Quá Trình Chế Biến Sản Xuất Mì Gói" (`claude/00_TONG_QUAN_DU_AN.md`, `claude/khu_vuc/*.md`).
