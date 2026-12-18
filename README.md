# Dashboard quản lý mỏ khoáng sản tỉnh Sơn La

Ứng dụng 1 tệp `index.html` (mở trực tiếp bằng trình duyệt, không cần máy chủ), dựng từ Biểu Excel
phương án thăm dò, khai thác khoáng sản (Phụ lục IV, 5A–5M của Quy hoạch tỉnh).

Giao diện dùng chung bộ CSS, biểu tượng và bố cục với phần mềm theo dõi dự án đầu tư (thanh bên theo nhóm, đầu trang,
khối "Cần chú ý", thẻ chỉ số điều hành, ngăn chi tiết bên phải): `src/app-mau.css` chép nguyên từ phần mềm đó, phần riêng ở `src/app.css`.

## Chức năng
- **Tổng quan**: "Cần chú ý" (lỗi tọa độ, chồng lấn, giấy phép hết hạn, chưa cập nhật), chỉ số điều hành, giấy phép hết hạn / sắp hết hạn (≤ 180 ngày),
  cơ cấu theo phụ lục, loại khoáng sản (số mỏ | diện tích), 15 xã nhiều mỏ nhất, điểm cần chú ý.
- **Tìm kiếm** (ô trên đầu trang, phím `/`): không phân biệt dấu; gõ từ 2 ký tự hiện gợi ý xã, phường / loại khoáng sản (lọc danh sách) và tên mỏ (mở chi tiết).
- **Giấy phép, thời hạn**: đã hết hạn, sắp hết hạn, còn hạn, đã cấp phép nhưng chưa nhập thời hạn.
- **Mỏ theo xã, phường**: 75 xã, phường — số mỏ, diện tích, loại khoáng sản, đã cấp phép, cảnh báo; xuất Excel.
- **Danh sách mỏ** (bố cục tra cứu): thẻ nhóm (Tất cả · Thăm dò, khai thác · Khoanh định bảo vệ · Đánh giá tiềm năng · Đưa ra khỏi QH); cây "Danh mục tra cứu" theo phụ lục → mục / loại KS / xã, có ô tìm và số đếm; "Bộ lọc đã lưu" (localStorage `ks_saved_filters`); kết quả nhóm theo mục (mở/thu gọn) hoặc bảng liền, sắp xếp, lọc thêm, chi tiết từng mỏ
  (tọa độ VN-2000 + WGS84, diện tích Biểu và diện tích tính từ tọa độ), **theo dõi quản lý** (tình trạng, tổ chức, giấy phép, thời hạn...).
- **Bản đồ**: ranh giới mỏ trên ảnh vệ tinh / bản đồ địa hình, địa giới 75 xã, phường; số hiệu điểm góc khi phóng to ≥ 15. Tô màu ranh giới theo loại khoáng sản hoặc tình trạng cấp phép (`ks_map_mode`). Tiện ích nổi trên bản đồ: **Tìm theo tọa độ** (VN-2000 X/Y theo KTT chọn, hoặc WGS84; hoặc bấm lên bản đồ) → xã, phường chứa điểm, khu vực mỏ chứa điểm, 3 mỏ gần nhất và khoảng cách; **Đo khoảng cách**, **Đo diện tích** (tính trên mặt phẳng VN-2000 KTT 104°, cùng cách tính diện tích từ tọa độ của Biểu). Chú giải thu gọn được (`ks_legend_open`).
- **Rà soát dữ liệu**: tọa độ ngoài phạm vi tỉnh (lỗi gõ số), ranh giới tự cắt, diện tích lệch Biểu > 10%, chỉ có 2 điểm,
  xã ghi trong Biểu khác vị trí tọa độ, các khu vực chồng lấn ranh giới. Xuất Excel kết quả.
- **Tạo KMZ từ tọa độ**: dán bảng tọa độ điểm góc (bất kỳ hồ sơ nào) → xem trước, diện tích, tải KMZ/KML; đổi 1 điểm WGS84 → VN-2000.
- **Xuất**: KMZ (toàn bộ / theo bộ lọc / từng mỏ; thư mục theo phụ lục hoặc loại KS; có thư mục điểm góc ẩn sẵn), Excel danh mục + tọa độ.

## Chuyển tọa độ VN-2000 → WGS84
Phép chiếu TM, kinh tuyến trục 104°00' (Sơn La), múi 3° (k0 = 0,9999), E0 = 500.000 m; tính chuyển 7 tham số
(ΔX −191,90441429; ΔY −39,30318279; ΔZ −111,45032835 m; ωx −0,00928836″; ωy 0,01975479″; ωz −0,00427372″; k 0,252906278 ppm),
giống `+towgs84` của PROJ cho VN-2000. Đã đối chiếu với PROJ: lệch < 1 cm (`tests/khoang-san.test.js`).
KMZ là tệp zip chứa `doc.kml`, tọa độ kinh độ,vĩ độ WGS84; mở được bằng Google Earth, Google My Maps, QGIS, ArcGIS.

## Dựng lại khi có Biểu mới
```bash
python3 build.py duong-dan/Bieu_QH.xlsx   # đọc Excel -> data-bieu-qh.js, ghép index.html, xuất kmz/
python3 build.py                          # chỉ ghép lại index.html + kmz/ từ data-bieu-qh.js hiện có
node --test tests/*.test.js
LIB_DIR=<thư mục có node_modules/playwright, leaflet, xlsx> node tests/e2e/smoke.js   # e2e trình duyệt (CI job e2e)
```
Hoặc nhập Biểu mới ngay trong ứng dụng (tab **Dữ liệu** → chọn tệp .xlsx; lưu trên trình duyệt đó).

Tệp: `ks-core.js` (đọc Biểu, chuyển tọa độ, diện tích, rà soát, KML/KMZ — dùng chung trình duyệt + Node),
`src/app.html|css|js` (giao diện), `data-bieu-qh.js` (dữ liệu Biểu, sinh tự động), `xuat-kmz.js`, `kmz/` (KMZ dựng sẵn).
Thư viện Leaflet (bản đồ) và SheetJS (Excel) tải từ CDN khi cần; ranh giới xã: `data-ranh-xa.js` (`XA_BOUNDARY`, GeoJSON 75 xã, phường theo NQ 1681/NQ-UBTVQH15) — từ tệp `ranh-75-xa-phuong-son-la.geojson`
(WGS84, 139.300 đỉnh) đơn giản hóa Douglas-Peucker dung sai 1 m còn 35.227 đỉnh, diện tích lệch ≤ 0,001%. Chỉ dùng hiển thị và đối chiếu vị trí.

Mã mỏ = `phụ lục-mục-thứ tự` (vd `5B-II-50`); thông tin theo dõi gắn theo mã, lưu localStorage — sao lưu bằng tab Dữ liệu.
Phát hành: Vercel theo `vercel.json` (chỉ `index.html` và `kmz/`).
