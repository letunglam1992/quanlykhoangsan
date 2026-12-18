// Kiểm thử trình duyệt (e2e) cho index.html — chạy trong CI (job e2e) hoặc máy:
//   LIB_DIR=<thư mục có node_modules/leaflet, xlsx> [PW=<đường dẫn playwright>] node tests/e2e/smoke.js
// Thư viện CDN được phục vụ từ LIB_DIR; ảnh nền bản đồ bị chặn (không cần mạng).
const path = require("path");
const assert = require("assert");
const { chromium } = require(process.env.PW || path.join(process.env.LIB_DIR || "", "node_modules/playwright"));
const LIB = path.join(process.env.LIB_DIR || "", "node_modules");
const HTML = "file://" + path.resolve(__dirname, "../../index.html");

async function trang(b, vp){
  const p = await b.newPage({ viewport: vp || { width: 1400, height: 950 } });
  p.errs = [];
  p.on("pageerror", e => p.errs.push(e.message));
  await p.route("**/*", r => {
    const u = r.request().url();
    if(u.startsWith("file:")) return r.continue();
    const f = /leaflet/.test(u) ? (u.endsWith(".css") ? "leaflet/dist/leaflet.css" : "leaflet/dist/leaflet.js") : /xlsx/.test(u) ? "xlsx/dist/xlsx.full.min.js" : null;
    return f ? r.fulfill({ path: path.join(LIB, f) }) : r.abort();
  });
  return p;
}
const buoc = (ten, v) => console.log("✓ " + ten + (v === undefined ? "" : " — " + JSON.stringify(v)));

(async () => {
  const b = await chromium.launch();
  try {
    const p = await trang(b);
    await p.goto(HTML + "#/overview");
    await p.waitForSelector(".kpi-card");
    buoc("Tổng quan", await p.$$eval(".kpi-card", x => x.length));

    // ---- Danh sách mỏ: thẻ nhóm, cây danh mục, kết quả nhóm theo mục ----
    await p.goto(HTML + "#/list"); await p.waitForSelector(".cat-tab");
    const tong = await p.$$eval("#view-list tr[data-id]", r => r.length);
    assert.ok(tong > 400, "danh sách đủ mỏ: " + tong);
    await p.click('[data-nh="pa"]');
    const pa = await p.$$eval("#view-list tr[data-id]", r => r.length);
    assert.ok(pa > 0 && pa < tong, "nhóm thăm dò, khai thác");
    await p.click('.tree-lbl[data-node*="\\"5B\\""]');
    const b5 = await p.$$eval("#view-list tr[data-id]", r => r.length);
    assert.ok(b5 > 0 && b5 < pa);
    assert.ok((await p.$$(".res-group")).length >= 2, "5B chia theo mục");
    buoc("Danh sách: tất cả / thăm dò, khai thác / PL 5B", [tong, pa, b5]);
    await p.click('[data-tb="xa"]'); await p.fill("#lk-q", "chieng");
    const xa = await p.$$eval("#lk-tree .tree-row", r => r.length);
    assert.ok(xa > 1, "tìm xã trong cây");
    await p.fill("#sv-name", "Thử e2e"); await p.click("#sv-form button");
    assert.ok(await p.$('[data-sv="0"]'), "lưu bộ lọc");
    await p.click('[data-lv="bang"]'); assert.strictEqual((await p.$$(".res-group")).length, 0);
    buoc("Cây theo xã, bộ lọc đã lưu, bảng liền", xa);

    // ---- Chi tiết mỏ + lưu theo dõi ----
    await p.click("#view-list tr[data-id]");
    await p.click('.drawer-tabs [data-tab="theodoi"]');
    await p.fill("[name=toChuc]", "Công ty TNHH Thử");
    await p.selectOption("[name=tinhTrang]", "Đã cấp phép khai thác");
    await p.click("#d-save");
    const luu = await p.evaluate(() => JSON.parse(localStorage.getItem("ks_theo_doi") || "{}"));
    assert.ok(Object.values(luu).some(v => v.toChuc === "Công ty TNHH Thử"));
    buoc("Lưu theo dõi mỏ");
    await p.keyboard.press("Escape");

    // ---- Bản đồ: vẽ ranh giới, tô màu theo tình trạng, tìm điểm, đo diện tích ----
    await p.evaluate(() => localStorage.removeItem("ks_filter")); await p.reload();
    await p.goto(HTML + "#/map"); await p.waitForSelector("[data-tool]");
    const duong = await p.$$eval("#map-canvas path.leaflet-interactive", x => x.length);
    assert.ok(duong > 300, "số ranh giới vẽ: " + duong);
    await p.click('[data-mode="tt"]');
    const chuGiai = await p.textContent("#m-leg");
    assert.ok(/Chú giải/.test(chuGiai));
    buoc("Bản đồ: ranh giới, tô màu theo tình trạng", duong);

    const m = await p.evaluate(() => { const m = DB_().byId["5A-I-1"], q = m.parts[0].pts;
      return { x: q.reduce((s, a) => s + a.x, 0) / q.length, y: q.reduce((s, a) => s + a.y, 0) / q.length, dt: m.parts[0].dienTichTinh }; });
    await p.click('[data-tool="find"]');
    await p.fill("#tf-a", String(m.x).replace(".", ",")); await p.fill("#tf-b", String(m.y));
    await p.click("#tf-form button[type=submit]");
    const kq = await p.textContent("#tf-res");
    assert.ok(/Nằm trong khu vực mỏ:\s*5A\.I\.1/.test(kq), kq);
    assert.ok(/Xã, phường:\s*Xã /.test(kq));
    buoc("Tìm điểm theo tọa độ VN-2000 → xã, mỏ chứa điểm");

    await p.click('[data-tool="area"]');
    const dt = await p.evaluate(() => { measurePts = DB_().byId["5A-I-1"].parts[0].pts.map(q => [q.lat, q.lon]); veDo(); return document.querySelector("#tm-val").textContent; });
    const ha = Number(/\(([\d.,]+) ha\)/.exec(dt)[1].replace(/\./g, "").replace(",", "."));
    assert.ok(Math.abs(ha - m.dt) < 0.01, dt + " ≠ " + m.dt);
    const box = await p.$eval("#map-canvas", e => { e.scrollIntoView(); const r = e.getBoundingClientRect(); return { x: r.x, y: r.y }; });
    await p.click('[data-tool="dist"]');
    await p.mouse.click(box.x + 200, box.y + 150); await p.mouse.click(box.x + 500, box.y + 150);
    const kc = await p.textContent("#tm-val");
    assert.ok(/Tổng chiều dài: [1-9]/.test(kc), kc);
    buoc("Đo diện tích (khớp diện tích tính từ tọa độ) và khoảng cách", [dt.trim(), kc.trim()]);
    assert.deepStrictEqual(p.errs, []);

    // ---- Điện thoại: không tràn ngang ----
    const d = await trang(b, { width: 390, height: 844 });
    for(const v of ["overview", "list", "map"]){
      await d.goto(HTML + "#/" + v); await d.waitForTimeout(400);
      const w = await d.evaluate(() => document.documentElement.scrollWidth);
      assert.ok(w <= 391, v + " tràn ngang: " + w);
    }
    assert.deepStrictEqual(d.errs, []);
    buoc("Giao diện điện thoại");
    console.log("E2E: đạt");
  } finally { await b.close(); }
})().catch(e => { console.error("E2E LỖI:", e.message); process.exit(1); });
