# CLAUDE.md — Dashboard quản lý mỏ khoáng sản tỉnh Sơn La

Trao đổi bằng **tiếng Việt**. Người dùng: cán bộ phòng KH-TC (đầu tư, đất đai, khoáng sản), lập trình viên lâu năm.

- Ứng dụng 1 tệp `index.html` **build từ nguồn** — không sửa trực tiếp. Sửa `src/app.html|css|js`, `ks-core.js`, rồi `python3 build.py`.
- `ks-core.js` (UMD, dùng chung trình duyệt + Node): đọc Biểu QH khoáng sản (PL IV, 5A–5M), VN-2000 ↔ WGS84
  (TM, KTT 104°, k0 0,9999, 7 tham số như +towgs84 PROJ), diện tích, rà soát, KML/KMZ (zip store).
- `data-bieu-qh.js` sinh từ Excel: `python3 build.py <Bieu.xlsx>`. `data-ranh-xa.js` = địa giới 75 xã, phường (chép từ kho du-an-dau-tu-son-la). Không đọc 2 tệp dữ liệu này và `index.html` (lớn).
- Kiểm tra sau mỗi thay đổi: `python3 build.py && node --test tests/*.test.js`. Commit cả `index.html`, `kmz/` đã build (CI so khớp).
- Mã mỏ `phụ lục-mục-thứ tự` (vd `5B-II-50`) là khóa của dữ liệu theo dõi (localStorage `ks_theo_doi`) — đừng đổi cách sinh mã.
- Rà soát chỉ cảnh báo, không tự sửa tọa độ của Biểu.
- Không ghi tên/ID model AI vào commit, PR, code.
