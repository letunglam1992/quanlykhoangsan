// Kiểm thử lõi dashboard mỏ khoáng sản (khoang-san/ks-core.js)
const test = require("node:test");
const assert = require("node:assert");
const zlib = require("zlib");
const K = require("../ks-core.js");

// Giá trị chuẩn tính bằng PROJ (pyproj): +proj=tmerc +lon_0=104 +k=0.9999 +x_0=500000 +ellps=WGS84
// +towgs84=-191.90441429,-39.30318279,-111.45032835,-0.00928836,0.01975479,-0.00427372,0.252906278
const REF = [
  [2348769.626, 569017.361, 21.231892215, 104.666790255],
  [2356109, 500306, 21.299503969, 104.004832070],
  [2410645.512, 464535.313, 21.791747565, 103.658909585],
  [2300708.315, 462276.503, 20.798694730, 103.639494609],
  [2397363.115, 525675.77, 21.671942128, 104.249992935],
];

test("VN-2000 -> WGS84 khớp PROJ (< 1e-7 độ ~ 1 cm)", () => {
  REF.forEach(([x, y, lat, lon]) => {
    const [a, b] = K.vn2000ToWgs84(x, y);
    assert.ok(Math.abs(a - lat) < 1e-7 && Math.abs(b - lon) < 1e-7, `${x},${y} -> ${a},${b}`);
  });
});

test("WGS84 -> VN-2000 ngược lại sai < 1 cm", () => {
  REF.forEach(([x, y, lat, lon]) => {
    const [X, Y] = K.wgs84ToVn2000(lat, lon);
    assert.ok(Math.abs(X - x) < 0.01 && Math.abs(Y - y) < 0.01, `${X},${Y}`);
  });
});

test("parseNum đọc số kiểu Việt Nam", () => {
  assert.strictEqual(K.parseNum("2351957,683"), 2351957.683);
  assert.strictEqual(K.parseNum("2.367.000,57"), 2367000.57);
  assert.strictEqual(K.parseNum("2311158.731"), 2311158.731);
  assert.strictEqual(K.parseNum(" 500306 "), 500306);
  assert.ok(isNaN(K.parseNum("Chưa có tọa độ điểm")));
});

test("parseXa tách danh sách xã có mã", () => {
  assert.deepStrictEqual(K.parseXa("23,Xã Mường Bú;\n24, Xã Chiềng Hoa"), ["Xã Mường Bú", "Xã Chiềng Hoa"]);
  assert.deepStrictEqual(K.parseXa("64,Phường Chiềng Sinh, 61,Phường Tô Hiệu"), ["Phường Chiềng Sinh", "Phường Tô Hiệu"]);
  assert.deepStrictEqual(K.parseXa("21,Xã Mường la"), ["Xã Mường La"]);
});

test("loaiTuTen lấy loại khoáng sản xuất hiện trước trong tên", () => {
  assert.strictEqual(K.loaiTuTen("Vàng (đồng) Chà Lào"), "Vàng");
  assert.strictEqual(K.loaiTuTen("Đồng - vàng Bản Sa"), "Đồng");
  assert.strictEqual(K.loaiTuTen("Mỏ than suối Bàng II"), "Than");
  assert.strictEqual(K.loaiTuTen("Dolomit Ten Ư"), "Dolomit, magnezit");
});

const HEAD = [["Phụ lục 5B: Phương án ... nhóm III (đá làm vật liệu xây dựng thông thường)"],
  ["Thứ tự", "Tên mỏ và vị trí địa lý", "Xã", "Tên điểm", "VN-2000, KTT 104o, múi chiếu 3o", null, "Diện tích\n(ha)"],
  [null, null, null, null, "X(m)", "Y(m)", "Khai thác"]];

test("parseWorkbook: mục, khu, diện tích, cảnh báo", () => {
  const rows = HEAD.concat([
    ["I", "CÁC ĐIỂM ĐÃ CÓ TRONG QUY HOẠCH TỈNH"],
    [1, "Mỏ đá A", "6,Xã Tô Múa", "Khu I", null, null, 1],
    [null, null, null, 1, 2325000, 580000], [null, null, null, 2, 2325000, 580100],
    [null, null, null, 3, 2324900, 580100], [null, null, null, 4, 2324900, 580000],
    [null, null, "7,Xã Chiềng Sơn", "Khu II", null, null, 0.5],
    [null, null, null, 1, 2324000, 580000], [null, null, null, 2, 2324000, 580100],
    [null, null, null, 3, 2323950, 580100], [null, null, null, 4, 2323950, 580000],
    ["II", "CÁC ĐIỂM BỔ SUNG"],
    [1, "Mỏ đá B", "8,Xã Mộc Châu", 1, "2.330.000,5", "577.593", 9],
    [null, null, null, 2, 2330100, 577700], [null, null, null, 3, 2330000, 577800],
    [],
    [null, null, null, 1.46, 2.55, 3.03],
  ]);
  const { mines, phuLuc } = K.parseWorkbook([{ name: "PL5B.Nhóm III", rows }]);
  assert.strictEqual(phuLuc[0].code, "5B");
  assert.strictEqual(mines.length, 2);
  const a = mines[0];
  assert.strictEqual(a.id, "5B-I-1");
  assert.strictEqual(a.parts.length, 2);
  assert.deepStrictEqual(a.parts.map(p => p.label), ["Khu I", "Khu II"]);
  assert.deepStrictEqual(a.xa, ["Xã Tô Múa", "Xã Chiềng Sơn"]);
  assert.strictEqual(a.dienTichBieu, 1.5);
  assert.strictEqual(a.dienTichTinh, 1.5);
  assert.strictEqual(a.canhBao.length, 0);
  assert.strictEqual(a.loai, "Đá làm VLXD thông thường");
  const b = mines[1];
  assert.strictEqual(b.id, "5B-II-1");
  assert.strictEqual(b.parts[0].pts.length, 3, "dòng rác sau dòng trống bị bỏ");
  assert.ok(b.canhBao.some(c => c.loai === "ngoai_tinh"), "Y gõ thiếu phần nghìn phải bị cảnh báo");
});

test("tự cắt và chồng lấn", () => {
  const sq = (x, y, d) => [{ x, y }, { x: x + d, y }, { x: x + d, y: y + d }, { x, y: y + d }];
  assert.ok(!K.selfIntersects(sq(0, 0, 10)));
  assert.ok(K.selfIntersects([{ x: 0, y: 0 }, { x: 10, y: 10 }, { x: 10, y: 0 }, { x: 0, y: 10 }]));
  assert.strictEqual(K.ringArea(sq(0, 0, 100)), 10000);
  const mk = (id, pts) => ({ id, parts: [{ kieu: "vung", pts }] });
  const ov = K.findOverlaps([mk("a", sq(0, 0, 10)), mk("b", sq(5, 5, 10)), mk("c", sq(50, 50, 5)), mk("d", sq(1, 1, 2))]);
  assert.deepStrictEqual(ov.map(p => p.sort().join("")).sort(), ["ab", "ad"]);
});

test("KMZ là zip hợp lệ chứa doc.kml đúng tọa độ", () => {
  const rows = HEAD.concat([[1, "Mỏ đá <A&B>", "6,Xã Tô Múa", 1, 2348769.626, 569017.361, 1],
    [null, null, null, 2, 2348769.626, 569117.361], [null, null, null, 3, 2348669.626, 569117.361]]);
  const { mines } = K.parseWorkbook([{ name: "PL5B", rows }]);
  const buf = Buffer.from(K.buildKmz(mines, { diemGoc: true }));
  assert.strictEqual(buf.readUInt32LE(0), 0x04034b50);
  const nameLen = buf.readUInt16LE(26), size = buf.readUInt32LE(18);
  assert.strictEqual(buf.slice(30, 30 + nameLen).toString(), "doc.kml");
  const kml = buf.slice(30 + nameLen, 30 + nameLen + size).toString("utf8");
  assert.strictEqual(K.crc32(new Uint8Array(buf.slice(30 + nameLen, 30 + nameLen + size))), buf.readUInt32LE(14));
  assert.ok(kml.includes("<name>5B.1 Mỏ đá &lt;A&amp;B&gt;</name>"));
  assert.ok(kml.includes("104.66679025,21.23189222,0"), "tọa độ lon,lat");
  assert.ok(/<LinearRing><coordinates>(\S+) .* \1<\/coordinates>/.test(kml), "vòng khép kín");
  assert.ok(buf.readUInt32LE(buf.length - 22) === 0x06054b50);
  assert.ok(zlib); // zip store không nén
});

test("parseCoordText đọc bảng tọa độ dán từ Word/Excel", () => {
  const parts = K.parseCoordText("Khu 1\n1\t2.356.109,00\t500.306,00\n2  2356158  500318\n3;2356114;500416\nKhu 2\nA 2356000 500000\nB 2356010 500010\nC 2356000 500020");
  assert.strictEqual(parts.length, 2);
  assert.strictEqual(parts[0].label, "Khu 1");
  assert.deepStrictEqual(parts[0].pts.map(p => [p.ten, p.x, p.y]), [["1", 2356109, 500306], ["2", 2356158, 500318], ["3", 2356114, 500416]]);
  assert.strictEqual(parts[1].pts[2].ten, "C");
});
