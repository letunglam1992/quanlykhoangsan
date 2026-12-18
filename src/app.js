/* Dashboard quản lý mỏ khoáng sản tỉnh Sơn La — ứng dụng 1 tệp.
 * Dữ liệu: KS_RAW (Biểu Excel nhúng) hoặc bản nhập mới lưu ở localStorage; theo dõi quản lý lưu localStorage.
 */
"use strict";
const K = KsCore;
const LS_RAW = "ks_raw", LS_TD = "ks_theo_doi", LS_FILTER = "ks_filter";
const TINH_TRANG = ["Chưa cấp phép", "Đang lập hồ sơ đấu giá", "Đã đấu giá quyền khai thác", "Đã cấp phép thăm dò",
  "Đã cấp phép khai thác", "Tạm dừng khai thác", "Đã đóng cửa mỏ", "Khoanh định bảo vệ", "Đưa ra khỏi quy hoạch"];
const CDN = {
  L: [["https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js", "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css"],
      ["https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.js", "https://cdn.jsdelivr.net/npm/leaflet@1.9.4/dist/leaflet.css"],
      ["https://unpkg.com/leaflet@1.9.4/dist/leaflet.js", "https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"]],
  XLSX: [["https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"],
         ["https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"]]
};

// ---------------- Tiện ích ----------------
const $ = (s, el) => (el || document).querySelector(s);
const $$ = (s, el) => Array.from((el || document).querySelectorAll(s));
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" }[c]));
const fmt = (v, d) => v == null || !isFinite(v) ? "" : K.fmtNum(v, d == null ? 2 : d);
const fmtInt = v => K.fmtNum(v, 0);
const normName = s => String(s || "").normalize("NFC").toLowerCase().replace(/^(xã|phường|thị trấn)\s+/, "").replace(/\s+/g, " ").trim();
function toast(msg, err){ const t = $("#toast"); t.textContent = msg; t.className = "toast show" + (err ? " err" : ""); clearTimeout(toast._t); toast._t = setTimeout(() => t.className = "toast", 3200); }
function lsGet(k, d){ try{ const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; }catch(e){ return d; } }
function lsSet(k, v){ try{ localStorage.setItem(k, JSON.stringify(v)); return true; }catch(e){ toast("Không lưu được vào bộ nhớ trình duyệt: " + e.message, true); return false; } }
function download(name, data, type){
  const blob = data instanceof Blob ? data : new Blob([data], { type: type || "application/octet-stream" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
}
const slug = s => String(s).normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d").replace(/Đ/g, "D").replace(/[^A-Za-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 60);
const today = () => new Date().toISOString().slice(0, 10);

const libState = {};
function loadLib(name){
  if(name === "L" && window.L) return Promise.resolve();
  if(name === "XLSX" && window.XLSX) return Promise.resolve();
  if(libState[name]) return libState[name];
  const tryOne = i => new Promise((res, rej) => {
    const set = CDN[name][i]; if(!set) return rej(new Error("Không tải được thư viện " + name + " (kiểm tra kết nối mạng)."));
    if(set[1]){ const l = document.createElement("link"); l.rel = "stylesheet"; l.href = set[1]; document.head.appendChild(l); }
    const s = document.createElement("script"); s.src = set[0];
    s.onload = res; s.onerror = () => { s.remove(); tryOne(i + 1).then(res, rej); };
    document.head.appendChild(s);
  });
  libState[name] = tryOne(0).catch(e => { delete libState[name]; throw e; });
  return libState[name];
}

// ---------------- Dữ liệu ----------------
let RAW = lsGet(LS_RAW, null) || KS_RAW;
let DB = null;            // {mines, phuLuc, byId}
let TD = lsGet(LS_TD, {}); // theo dõi quản lý theo mã mỏ
let OVERLAPS = null;
const COLORS = {};

const XA_LIST = (typeof XA_BOUNDARY !== "undefined" ? XA_BOUNDARY.features : []).map(f => ({ ten: f.properties.ten, key: normName(f.properties.ten), f }));
function xaChuan(x){
  const k = normName(String(x || "").replace(/^\s*\d+\s*[.)]\s*/, ""));
  const z = XA_LIST.find(z => z.key === k) || XA_LIST.find(z => z.key.replace(/^(xa|phuong) /, "") === k.replace(/^(xa|phuong) /, ""));
  return z ? z.ten : null;
}
function ringContains(ring, lon, lat){
  let inside = false;
  for(let i = 0, j = ring.length - 1; i < ring.length; j = i++){
    const a = ring[i], b = ring[j];
    if(((a[1] > lat) !== (b[1] > lat)) && (lon < (b[0] - a[0]) * (lat - a[1]) / (b[1] - a[1]) + a[0])) inside = !inside;
  }
  return inside;
}
function xaAt(lat, lon){
  for(const x of XA_LIST){
    const g = x.f.geometry, polys = g.type === "Polygon" ? [g.coordinates] : g.coordinates;
    for(const p of polys){ if(ringContains(p[0], lon, lat) && !p.slice(1).some(h => ringContains(h, lon, lat))) return x.ten; }
  }
  return null;
}

function loadDb(){
  const r = K.parseWorkbook(RAW.sheets);
  OVERLAPS = null;
  r.mines.forEach(m => {
    K.colorFor(m.loai, COLORS);
    m.secKind = /bổ sung/i.test(m.section) ? "Bổ sung mới" : (/đã có/i.test(m.section) ? "Đã có trong QH tỉnh" : "Khác");
    if(m.pl === "5H") m.secKind = "Đưa ra khỏi QH";
    // đối chiếu xã: các điểm góc rơi vào xã nào (theo địa giới 75 xã, phường)
    if(XA_LIST.length && m.parts.length){
      const found = new Set();
      m.parts.forEach(p => p.pts.forEach(pt => { const x = xaAt(pt.lat, pt.lon); if(x) found.add(x); }));
      if(m.tam){ const x = xaAt(m.tam[0], m.tam[1]); if(x) found.add(x); }
      m.xaBanDo = Array.from(found);
      const ghi = m.xa.map(normName);
      if(!found.size && !m.canhBao.some(c => c.loai === "ngoai_tinh"))
        m.canhBao.push({ loai:"ngoai_tinh", msg:"Không điểm nào nằm trong địa giới 75 xã, phường của tỉnh" });
      else if(ghi.length && found.size && !m.xaBanDo.some(x => ghi.includes(normName(x))))
        m.canhBao.push({ loai:"sai_xa", msg:"Biểu ghi " + m.xa.join("; ") + " nhưng tọa độ nằm trong " + m.xaBanDo.join("; ") });
      if(!m.xa.length && m.xaBanDo.length) m.xa = m.xaBanDo.slice();
    }
  });
  DB = { mines: r.mines, phuLuc: r.phuLuc, byId: {} };
  r.mines.forEach(m => DB.byId[m.id] = m);
  $("#nguon-du-lieu").textContent = "Nguồn: " + (RAW.nguon || "Biểu Excel") + " · " + r.mines.length + " khu vực mỏ/điểm khoáng sản · cập nhật dữ liệu " + (RAW.ngay || "");
}
const tdOf = m => TD[m.id] || {};
function tinhTrang(m){
  const t = tdOf(m).tinhTrang;
  if(t) return t;
  if(m.pl === "5H") return "Đưa ra khỏi quy hoạch";
  if(m.tinhTrangBieu) return m.tinhTrangBieu.replace(/^./, c => c.toUpperCase());
  return "Chưa cập nhật";
}
function hanGiayPhep(m){
  const h = tdOf(m).thoiHan; if(!h) return null;
  const d = (new Date(h) - new Date(today())) / 86400000;
  return isFinite(d) ? Math.round(d) : null;
}
const getOverlaps = () => OVERLAPS || (OVERLAPS = K.findOverlaps(DB.mines));

// ---------------- Bộ lọc dùng chung (danh sách + bản đồ) ----------------
let F = Object.assign({ q:"", pl:"", loai:"", xa:"", sec:"", tt:"", cb:false }, lsGet(LS_FILTER, {}));
function applyFilter(list){
  const q = normName(F.q);
  return list.filter(m => {
    if(F.pl && m.pl !== F.pl) return false;
    if(F.loai && m.loai !== F.loai) return false;
    if(F.xa && !m.xa.concat(m.xaBanDo || []).some(x => xaChuan(x) === F.xa)) return false;
    if(F.sec && m.secKind !== F.sec) return false;
    if(F.tt && tinhTrang(m) !== F.tt) return false;
    if(F.cb && !m.canhBao.length) return false;
    if(q && !normName(m.id + " " + m.ten + " " + m.xaText + " " + m.xa.join(" ") + " " + m.loai + " " + m.ghiChu + " " + (tdOf(m).toChuc || "") + " " + (tdOf(m).giayPhep || "")).includes(q)) return false;
    return true;
  });
}
function uniq(arr){ return Array.from(new Set(arr.filter(Boolean))).sort((a, b) => a.localeCompare(b, "vi")); }
function filterHtml(){
  const opt = (vals, cur, all) => `<option value="">${all}</option>` + vals.map(v => { const k = Array.isArray(v) ? v[0] : v, t = Array.isArray(v) ? v[1] : v; return `<option value="${esc(k)}"${k === cur ? " selected" : ""}>${esc(t)}</option>`; }).join("");
  const xas = uniq(DB.mines.flatMap(m => m.xa.concat(m.xaBanDo || [])).map(xaChuan));
  return `<div class="filters">
    <label>Tìm kiếm<input type="search" data-f="q" value="${esc(F.q)}" placeholder="Tên mỏ, xã, tổ chức, số giấy phép..."></label>
    <label>Phụ lục<select data-f="pl">${opt(DB.phuLuc.map(p => [p.code, p.code + " — " + p.ten]), F.pl, "Tất cả phụ lục")}</select></label>
    <label>Loại khoáng sản<select data-f="loai">${opt(uniq(DB.mines.map(m => m.loai)), F.loai, "Tất cả")}</select></label>
    <label>Xã, phường<select data-f="xa">${opt(xas, F.xa, "Tất cả")}</select></label>
    <label>Quy hoạch<select data-f="sec">${opt(["Đã có trong QH tỉnh", "Bổ sung mới", "Đưa ra khỏi QH", "Khác"], F.sec, "Tất cả")}</select></label>
    <label>Tình trạng<select data-f="tt">${opt(uniq(DB.mines.map(tinhTrang)), F.tt, "Tất cả")}</select></label>
    <label class="chk"><input type="checkbox" data-f="cb"${F.cb ? " checked" : ""}> Chỉ mỏ có cảnh báo</label>
    <button class="btn sm" data-f-reset>Xóa lọc</button>
  </div>`;
}
function bindFilter(root, rerender){
  $$("[data-f]", root).forEach(el => {
    const ev = el.type === "search" ? "input" : "change";
    el.addEventListener(ev, () => { F[el.dataset.f] = el.type === "checkbox" ? el.checked : el.value; lsSet(LS_FILTER, F); rerender(); });
  });
  const r = $("[data-f-reset]", root);
  if(r) r.onclick = () => { F = { q:"", pl:"", loai:"", xa:"", sec:"", tt:"", cb:false }; lsSet(LS_FILTER, F); render(); };
}
function goList(patch){ F = Object.assign({ q:"", pl:"", loai:"", xa:"", sec:"", tt:"", cb:false }, patch); lsSet(LS_FILTER, F); show("list"); }

// ---------------- Điều hướng ----------------
let current = "overview";
function show(v){
  current = v; location.hash = "#/" + v;
  $$("#tabs button").forEach(b => b.classList.toggle("active", b.dataset.view === v));
  $$(".view").forEach(s => s.classList.toggle("active", s.id === "view-" + v));
  render();
}
function render(){
  ({ overview:renderOverview, list:renderList, map:renderMap, review:renderReview, tool:renderTool, data:renderData })[current]();
}

// ---------------- Tổng quan ----------------
function barsHtml(rows, key, max){
  max = max || Math.max(1, ...rows.map(r => r.v));
  return `<div class="bars">${rows.map(r => `<div class="bar" data-go='${esc(JSON.stringify(r.go || {}))}' title="${esc(r.n)}">
    <span class="n">${r.color ? `<span class="dot" style="background:${r.color}"></span>` : ""}${esc(r.n)}</span>
    <span class="t"><i style="width:${(r.v / max * 100).toFixed(1)}%;background:${r.color || "var(--primary)"}"></i></span>
    <span class="c">${esc(r.c)}</span></div>`).join("")}</div>`;
}
function groupBy(list, fn){ const g = {}; list.forEach(m => { [].concat(fn(m)).forEach(k => { if(!k) return; (g[k] = g[k] || []).push(m); }); }); return g; }
// Diện tích quản lý: theo Biểu; Biểu không ghi (vd PL 5B) thì lấy diện tích tính từ tọa độ (trừ mỏ có tọa độ lỗi)
const dtQL = m => m.dienTichBieu != null ? m.dienTichBieu : (m.dienTichTinh != null && !m.canhBao.some(c => c.loai === "ngoai_tinh") ? m.dienTichTinh : 0);
const sumDt = list => list.reduce((s, m) => s + dtQL(m), 0);

function renderOverview(){
  const M = DB.mines, el = $("#view-overview");
  const vung = M.filter(m => m.kieu === "vung"), diem = M.filter(m => m.kieu === "diem"), khong = M.filter(m => m.kieu === "khong");
  const trongQH = M.filter(m => m.pl !== "5H" && m.pl !== "5M" && m.pl !== "IV");
  const canhBao = M.filter(m => m.canhBao.length);
  const het = M.filter(m => { const d = hanGiayPhep(m); return d != null && d <= 180; }).sort((a, b) => hanGiayPhep(a) - hanGiayPhep(b));
  const byPl = DB.phuLuc.map(p => { const l = M.filter(m => m.pl === p.code); return { n: p.code + " — " + p.ten, v: l.length, c: l.length + " · " + fmt(sumDt(l), 1) + " ha", go: { pl: p.code } }; });
  const gl = groupBy(M, m => m.loai);
  const byLoai = Object.keys(gl).map(k => ({ n: k, v: gl[k].length, c: gl[k].length + " · " + fmt(sumDt(gl[k]), 1) + " ha", color: COLORS[k], go: { loai: k } })).sort((a, b) => b.v - a.v);
  const gx = groupBy(M.filter(m => m.pl !== "5H"), m => (m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa));
  const byXa = Object.keys(gx).map(k => ({ n: k, v: gx[k].length, c: gx[k].length + " · " + fmt(sumDt(gx[k]), 1) + " ha", go: { xa: k } })).sort((a, b) => b.v - a.v).slice(0, 20);
  const gt = groupBy(M, tinhTrang);
  const byTt = Object.keys(gt).map(k => ({ n: k, v: gt[k].length, c: String(gt[k].length), go: { tt: k } })).sort((a, b) => b.v - a.v);
  el.innerHTML = `
  <div class="kpis">
    <div class="kpi" data-go='{}'><div class="v">${fmtInt(M.length)}</div><div class="l">Khu vực mỏ, điểm khoáng sản trong Biểu</div></div>
    <div class="kpi" data-go='{"pl":"","sec":"Đã có trong QH tỉnh"}'><div class="v">${fmtInt(trongQH.length)}</div><div class="l">Thuộc phương án thăm dò, khai thác (PL 5A–5L, trừ 5H)</div></div>
    <div class="kpi"><div class="v">${fmt(sumDt(trongQH), 1)}</div><div class="l">Tổng diện tích (ha), PL 5A–5L trừ 5H — theo Biểu, Biểu không ghi thì tính từ tọa độ</div></div>
    <div class="kpi"><div class="v">${fmtInt(vung.length)} / ${fmtInt(diem.length)}</div><div class="l">Có ranh giới vùng / chỉ có điểm</div></div>
    <div class="kpi ${khong.length ? "warn" : ""}"><div class="v">${fmtInt(khong.length)}</div><div class="l">Chưa có tọa độ</div></div>
    <div class="kpi ${canhBao.length ? "warn" : ""}" data-go='{"cb":true}'><div class="v">${fmtInt(canhBao.length)}</div><div class="l">Mỏ có cảnh báo dữ liệu (xem Rà soát)</div></div>
    <div class="kpi ${het.length ? "bad" : ""}"><div class="v">${fmtInt(het.length)}</div><div class="l">Giấy phép hết hạn / còn ≤ 180 ngày</div></div>
  </div>
  <div class="grid g2">
    <div class="panel"><h2>Theo phụ lục của Biểu</h2>${barsHtml(byPl)}</div>
    <div class="panel"><h2>Theo loại khoáng sản</h2>${barsHtml(byLoai)}</div>
    <div class="panel"><h2>20 xã, phường có nhiều mỏ nhất <span class="muted small">(theo vị trí tọa độ trên địa giới)</span></h2>${barsHtml(byXa)}</div>
    <div class="panel"><h2>Theo tình trạng quản lý</h2>${barsHtml(byTt)}
      <p class="muted small">Tình trạng nhập ở chi tiết từng mỏ (mục “Theo dõi quản lý”). Mỏ chưa nhập lấy theo cột tình trạng của Biểu, nếu có.</p>
      ${het.length ? `<h3>Giấy phép cần lưu ý</h3><table class="t"><tr><th>Mỏ</th><th>Tổ chức</th><th>Hết hạn</th><th class="num">Còn (ngày)</th></tr>${het.slice(0, 10).map(m => `<tr class="click" data-id="${m.id}"><td>${esc(m.ten)}</td><td>${esc(tdOf(m).toChuc)}</td><td>${esc(tdOf(m).thoiHan)}</td><td class="num">${hanGiayPhep(m)}</td></tr>`).join("")}</table>` : ""}
    </div>
  </div>`;
  $$("[data-go]", el).forEach(b => b.onclick = () => goList(JSON.parse(b.dataset.go)));
  $$("tr[data-id]", el).forEach(r => r.onclick = () => openDetail(r.dataset.id));
}

// ---------------- Danh sách ----------------
let sortKey = "pl", sortDir = 1;
const COLS = [
  ["pl", "PL", m => m.pl], ["tt", "TT", m => m.tt], ["ten", "Tên mỏ, vị trí", m => m.ten], ["xa", "Xã, phường", m => m.xa.join("; ")],
  ["loai", "Loại khoáng sản", m => m.loai], ["sec", "Quy hoạch", m => m.secKind],
  ["dt", "DT Biểu (ha)", m => m.dienTichBieu, "num"], ["dtt", "DT tính (ha)", m => m.dienTichTinh, "num"],
  ["khu", "Khu/điểm", m => m.parts.length ? m.parts.length + " / " + m.parts.reduce((s, p) => s + p.pts.length, 0) : "", "num"],
  ["ttql", "Tình trạng", tinhTrang], ["cb", "Cảnh báo", m => m.canhBao.length]
];
function renderList(){
  const el = $("#view-list");
  const list = applyFilter(DB.mines);
  const col = COLS.find(c => c[0] === sortKey) || COLS[0];
  list.sort((a, b) => {
    let x = col[2](a), y = col[2](b);
    if(sortKey === "pl"){ x = a.pl + "|" + a.sectionCode + "|" + String(a.tt).padStart(4, "0"); y = b.pl + "|" + b.sectionCode + "|" + String(b.tt).padStart(4, "0"); }
    if(x == null || x === "") return 1; if(y == null || y === "") return -1;
    return (typeof x === "number" && typeof y === "number" ? x - y : String(x).localeCompare(String(y), "vi")) * sortDir;
  });
  el.innerHTML = `<div class="panel">${filterHtml()}
    <div class="row" style="margin-bottom:10px;justify-content:space-between">
      <span class="muted">${fmtInt(list.length)} mỏ/điểm · ${fmt(list.reduce((s, m) => s + (m.dienTichBieu || 0), 0), 2)} ha theo Biểu · ${fmt(list.reduce((s, m) => s + (m.dienTichTinh != null && !m.canhBao.some(c => c.loai === "ngoai_tinh") ? m.dienTichTinh : 0), 0), 2)} ha tính từ tọa độ (không tính mỏ có tọa độ lỗi)</span>
      <span class="row"><button class="btn sm" id="l-kmz">Tải KMZ theo bộ lọc</button><button class="btn sm" id="l-xlsx">Xuất Excel theo bộ lọc</button><button class="btn sm" id="l-map">Xem trên bản đồ</button></span>
    </div>
    <div class="tbl-wrap"><table class="t"><thead><tr>${COLS.map(c => `<th data-k="${c[0]}" class="${c[3] || ""}">${c[1]}${c[0] === sortKey ? (sortDir > 0 ? " ▲" : " ▼") : ""}</th>`).join("")}</tr></thead>
    <tbody>${list.map(m => `<tr class="click" data-id="${m.id}">
      <td>${m.pl}</td><td>${m.sectionCode ? esc(m.sectionCode) + "." : ""}${m.tt}</td><td>${esc(m.ten)}</td><td>${esc(m.xa.join("; "))}</td>
      <td><span class="dot" style="background:${COLORS[m.loai]}"></span>${esc(m.loai)}</td><td class="small">${esc(m.secKind)}</td>
      <td class="num">${fmt(m.dienTichBieu)}</td><td class="num">${fmt(m.dienTichTinh)}</td>
      <td class="num">${m.parts.length ? m.parts.length + " / " + m.parts.reduce((s, p) => s + p.pts.length, 0) : '<span class="chip warn">chưa có</span>'}</td>
      <td class="small">${esc(tinhTrang(m))}</td>
      <td>${m.canhBao.length ? `<span class="chip ${m.canhBao.some(c => c.loai === "ngoai_tinh" || c.loai === "tu_cat") ? "bad" : "warn"}" title="${esc(m.canhBao.map(c => c.msg).join("\n"))}">${m.canhBao.length}</span>` : ""}</td></tr>`).join("") || `<tr><td colspan="${COLS.length}" class="empty">Không có mỏ nào khớp bộ lọc. <a class="lnk" data-f-reset>Xóa lọc</a></td></tr>`}</tbody></table></div></div>`;
  bindFilter(el, renderList);
  $$("th[data-k]", el).forEach(th => th.onclick = () => { if(sortKey === th.dataset.k) sortDir = -sortDir; else { sortKey = th.dataset.k; sortDir = 1; } renderList(); });
  $$("tr[data-id]", el).forEach(r => r.onclick = () => openDetail(r.dataset.id));
  $("#l-kmz").onclick = () => exportKmz(list, "mo-khoang-san-loc");
  $("#l-xlsx").onclick = () => exportExcel(list);
  $("#l-map").onclick = () => show("map");
}

// ---------------- Chi tiết ----------------
function openDetail(id){
  const m = DB.byId[id]; if(!m) return;
  const td = tdOf(m), dms = lsGet("ks_dms", false);
  const ov = getOverlaps().filter(p => p.includes(m.id)).map(p => DB.byId[p[0] === m.id ? p[1] : p[0]]);
  $("#drawer-body").innerHTML = `
    <div class="row" style="justify-content:space-between"><span class="chip info">Phụ lục ${m.pl}${m.section ? " · " + esc(m.section) : ""} · TT ${m.tt}</span><button class="btn sm" id="d-close">Đóng ✕</button></div>
    <h2 style="margin-top:10px">${esc(m.ten)}</h2>
    <div class="row"><span class="chip"><span class="dot" style="background:${COLORS[m.loai]}"></span>${esc(m.loai)}</span><span class="chip ok">${esc(tinhTrang(m))}</span><span class="chip">${esc(m.secKind)}</span></div>
    ${m.canhBao.map(c => `<div class="alert ${c.loai === "ngoai_tinh" || c.loai === "tu_cat" ? "bad" : "warn"}">⚠ ${esc(c.msg)}</div>`).join("")}
    ${ov.length ? `<div class="alert info">Ranh giới chồng lấn với: ${ov.map(o => `<a class="lnk" data-open="${o.id}">${esc(o.pl + "." + o.tt + " " + o.ten)}</a>`).join("; ")}</div>` : ""}
    <dl class="kv">
      <dt>Xã, phường (theo Biểu)</dt><dd>${esc(m.xaText || m.xa.join("; ")) || "—"}</dd>
      <dt>Xã, phường (theo tọa độ)</dt><dd>${esc((m.xaBanDo || []).join("; ")) || "—"}</dd>
      <dt>Diện tích theo Biểu</dt><dd>${m.dienTichBieu != null ? fmt(m.dienTichBieu, 3) + " ha" : "—"}${m.dienTichPhuTro != null ? " (phụ trợ " + fmt(m.dienTichPhuTro, 2) + " ha)" : ""}</dd>
      <dt>Diện tích tính từ tọa độ</dt><dd>${m.dienTichTinh != null ? fmt(m.dienTichTinh, 2) + " ha" + (m.lechDienTich != null ? ` <span class="muted">(lệch ${m.lechDienTich > 0 ? "+" : ""}${String(m.lechDienTich).replace(".", ",")}%)</span>` : "") : "—"}</dd>
      ${m.tinhTrangBieu ? `<dt>Tình trạng (Biểu)</dt><dd>${esc(m.tinhTrangBieu)}</dd>` : ""}
      ${m.mucTieu ? `<dt>Mục tiêu</dt><dd>${esc(m.mucTieu)}</dd>` : ""}
      ${m.ghiChu ? `<dt>Ghi chú (Biểu)</dt><dd>${esc(m.ghiChu)}</dd>` : ""}
      <dt>Nguồn</dt><dd class="small muted">Sheet “${esc(m.sheet)}”, dòng ${m.row}</dd>
    </dl>
    <div class="row"><button class="btn primary" id="d-map" ${m.parts.length ? "" : "disabled"}>Xem trên bản đồ</button>
      <button class="btn" id="d-kmz" ${m.parts.length ? "" : "disabled"}>Tải KMZ mỏ này</button>
      <button class="btn" id="d-copy" ${m.parts.length ? "" : "disabled"}>Sao chép tọa độ</button></div>
    <h3>Theo dõi quản lý</h3>
    <div class="form" id="d-form">
      <label>Tình trạng<select name="tinhTrang"><option value="">— Chưa cập nhật —</option>${TINH_TRANG.map(t => `<option${td.tinhTrang === t ? " selected" : ""}>${t}</option>`).join("")}</select></label>
      <label>Tổ chức, cá nhân<input name="toChuc" value="${esc(td.toChuc)}"></label>
      <label>Số giấy phép / quyết định<input name="giayPhep" value="${esc(td.giayPhep)}"></label>
      <label>Ngày cấp<input type="date" name="ngayCap" value="${esc(td.ngayCap)}"></label>
      <label>Thời hạn đến<input type="date" name="thoiHan" value="${esc(td.thoiHan)}"></label>
      <label>Công suất / trữ lượng<input name="congSuat" value="${esc(td.congSuat)}"></label>
      <label class="full">Ghi chú theo dõi<textarea name="ghiChu" rows="2">${esc(td.ghiChu)}</textarea></label>
    </div>
    <div class="row" style="margin-top:8px"><button class="btn primary" id="d-save">Lưu theo dõi</button>${td.capNhat ? `<span class="muted small">Cập nhật lần cuối ${esc(td.capNhat)}</span>` : ""}</div>
    <h3>Tọa độ điểm góc <span class="muted small">(VN-2000, KTT 104°00', múi chiếu 3°; WGS84 tính theo tham số 7 bước)</span>
      <label class="small" style="font-weight:400;margin-left:10px"><input type="checkbox" id="d-dms"${dms ? " checked" : ""}> độ-phút-giây</label></h3>
    ${m.parts.map(p => `<p><b>${esc(p.label || "Ranh giới")}</b> — ${p.pts.length} điểm${p.dienTich != null ? " · Biểu " + fmt(p.dienTich, 3) + " ha" : ""}${p.dienTichTinh != null ? " · tính " + fmt(p.dienTichTinh, 2) + " ha" : ""}</p>
      <table class="t"><tr><th>Điểm</th><th class="num">X (m)</th><th class="num">Y (m)</th><th class="num">Vĩ độ</th><th class="num">Kinh độ</th></tr>
      ${p.pts.map(pt => `<tr><td>${esc(pt.ten)}</td><td class="num">${fmt(pt.x, 3)}</td><td class="num">${fmt(pt.y, 3)}</td><td class="num">${dms ? K.toDms(pt.lat) : pt.lat.toFixed(7)}</td><td class="num">${dms ? K.toDms(pt.lon) : pt.lon.toFixed(7)}</td></tr>`).join("")}</table>`).join("") || '<p class="muted">Biểu chưa có tọa độ.</p>'}`;
  $("#drawer").classList.add("open"); $("#drawer-mask").classList.add("open");
  $("#d-close").onclick = closeDetail;
  $$("[data-open]", $("#drawer")).forEach(a => a.onclick = () => openDetail(a.dataset.open));
  $("#d-dms").onchange = e => { lsSet("ks_dms", e.target.checked); openDetail(id); };
  $("#d-map").onclick = () => { closeDetail(); focusId = m.id; show("map"); };
  $("#d-kmz").onclick = () => exportKmz([m], m.pl + "-" + m.tt + "-" + slug(m.ten));
  $("#d-copy").onclick = () => {
    const tsv = ["Khu\tĐiểm\tX\tY\tVĩ độ\tKinh độ"].concat(m.parts.flatMap(p => p.pts.map(pt => [p.label, pt.ten, pt.x, pt.y, pt.lat, pt.lon].join("\t")))).join("\n");
    navigator.clipboard.writeText(tsv).then(() => toast("Đã sao chép tọa độ — dán vào Excel"), () => toast("Trình duyệt chặn sao chép", true));
  };
  $("#d-save").onclick = () => {
    const v = {}; $$("#d-form [name]").forEach(i => { if(i.value.trim()) v[i.name] = i.value.trim(); });
    if(v.ngayCap && v.thoiHan && v.thoiHan < v.ngayCap){ toast("Thời hạn đến phải sau ngày cấp", true); return; }
    v.capNhat = new Date().toLocaleString("vi-VN");
    TD[m.id] = v; lsSet(LS_TD, TD); toast("Đã lưu theo dõi mỏ"); openDetail(id); if(current !== "map") render();
  };
}
function closeDetail(){ $("#drawer").classList.remove("open"); $("#drawer-mask").classList.remove("open"); }

// ---------------- Bản đồ ----------------
let MAP = null, mineLayer = null, xaLayer = null, vxLayer = null, focusId = null, layerById = {};
const hiddenLoai = new Set();
function renderMap(){
  const el = $("#view-map");
  if(!window.L){
    el.innerHTML = '<div class="panel empty">Đang tải thư viện bản đồ...</div>';
    loadLib("L").then(() => current === "map" && renderMap()).catch(e => el.innerHTML = `<div class="panel empty">${esc(e.message)} <button class="btn" onclick="renderMap()">Thử lại</button></div>`);
    return;
  }
  if(!MAP){
    el.innerHTML = `<div class="map-layout"><div class="map-side" id="map-side"></div><div id="map-canvas"></div></div>`;
    MAP = L.map("map-canvas", { preferCanvas: false }).setView([21.2, 104.0], 9);
    const osm = L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", { maxZoom: 19, attribution: "© OpenStreetMap" });
    const sat = L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", { maxZoom: 19, attribution: "Esri, Maxar" });
    const lbl = L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}", { maxZoom: 19 });
    const topo = L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Topo_Map/MapServer/tile/{z}/{y}/{x}", { maxZoom: 19, attribution: "Esri" });
    sat.addTo(MAP); lbl.addTo(MAP);
    MAP.createPane("xaPane").style.zIndex = 350;
    xaLayer = XA_LIST.length ? L.geoJSON(XA_BOUNDARY, { pane: "xaPane", style: { color: "#ffffff", weight: 1.2, opacity: 0.9, fillOpacity: 0, dashArray: "4 3" },
      onEachFeature: (f, l) => l.bindTooltip(f.properties.ten, { sticky: true }) }) : null;
    if(xaLayer) xaLayer.addTo(MAP);
    const ov = { "Nhãn địa danh": lbl }; if(xaLayer) ov["Địa giới 75 xã, phường"] = xaLayer;
    L.control.layers({ "Ảnh vệ tinh": sat, "Bản đồ địa hình": topo, "Bản đồ đường phố": osm }, ov).addTo(MAP);
    L.control.scale({ imperial: false }).addTo(MAP);
    vxLayer = L.layerGroup().addTo(MAP);
    MAP.on("zoomend moveend", drawVertexLabels);
  } else setTimeout(() => MAP.invalidateSize(), 50);
  drawMines();
}
function mapSideHtml(list){
  const loais = uniq(DB.mines.map(m => m.loai));
  return filterHtml() + `<div class="muted small">${fmtInt(list.length)} mỏ/điểm có tọa độ khớp bộ lọc</div>
    <div class="row" style="margin:8px 0"><button class="btn sm" id="m-fit">Thu phóng vừa</button><button class="btn sm primary" id="m-kmz">Tải KMZ đang hiển thị</button></div>
    <div class="legend"><b class="small">Chú giải (bấm để ẩn/hiện)</b>${loais.map(l => `<label><input type="checkbox" data-loai="${esc(l)}"${hiddenLoai.has(l) ? "" : " checked"}><span class="dot" style="background:${COLORS[l]}"></span>${esc(l)}</label>`).join("")}</div>
    <p class="muted small">Phóng to ≥ 15 để hiện số hiệu điểm góc. Ranh giới vẽ từ tọa độ VN-2000 của Biểu, chuyển sang WGS84.</p>`;
}
function drawMines(){
  const list = applyFilter(DB.mines).filter(m => m.parts.length && !hiddenLoai.has(m.loai) && !m.canhBao.some(c => c.loai === "ngoai_tinh" && /kiểm tra lỗi gõ/.test(c.msg)));
  const bad = applyFilter(DB.mines).filter(m => m.canhBao.some(c => c.loai === "ngoai_tinh" && /kiểm tra lỗi gõ/.test(c.msg)));
  const side = $("#map-side");
  side.innerHTML = mapSideHtml(list) + (bad.length ? `<div class="alert warn small">${bad.length} mỏ có điểm tọa độ sai (ngoài tỉnh) không vẽ: ${bad.map(m => `<a class="lnk" data-open="${m.id}">${m.pl}.${m.tt}</a>`).join(", ")}</div>` : "");
  bindFilter(side, drawMines);
  $$("[data-loai]", side).forEach(c => c.onchange = () => { c.checked ? hiddenLoai.delete(c.dataset.loai) : hiddenLoai.add(c.dataset.loai); drawMines(); });
  $$("[data-open]", side).forEach(a => a.onclick = () => openDetail(a.dataset.open));
  if(mineLayer) MAP.removeLayer(mineLayer);
  mineLayer = L.featureGroup(); layerById = {};
  list.forEach(m => {
    const color = COLORS[m.loai], g = L.featureGroup();
    m.parts.forEach(p => {
      if(p.kieu === "vung") L.polygon(p.pts.map(q => [q.lat, q.lon]), { color, weight: 2, fillOpacity: 0.3 }).addTo(g);
      else p.pts.forEach(q => L.circleMarker([q.lat, q.lon], { radius: 6, color: "#fff", weight: 1.5, fillColor: color, fillOpacity: 1 }).addTo(g));
    });
    g.bindTooltip(esc(m.pl + "." + m.tt + " " + m.ten), { sticky: true });
    g.bindPopup(() => `<b>${esc(m.ten)}</b><br><span class="small">${esc(m.loai)} · ${esc(m.xa.join("; "))}<br>Phụ lục ${m.pl} — ${esc(m.secKind)}<br>
      ${m.dienTichBieu != null ? "Diện tích Biểu: " + fmt(m.dienTichBieu) + " ha<br>" : ""}${m.dienTichTinh != null ? "Diện tích tính: " + fmt(m.dienTichTinh) + " ha<br>" : ""}Tình trạng: ${esc(tinhTrang(m))}</span><br>
      <button class="btn sm" onclick="openDetail('${m.id}')">Chi tiết</button> <button class="btn sm" onclick="exportKmz([DB.byId['${m.id}']],'${m.pl}-${m.tt}')">KMZ</button>`);
    g.addTo(mineLayer); layerById[m.id] = g;
  });
  mineLayer.addTo(MAP);
  $("#m-fit").onclick = () => { const b = mineLayer.getBounds(); if(b.isValid()) MAP.fitBounds(b, { padding: [20, 20] }); };
  $("#m-kmz").onclick = () => exportKmz(list, "mo-khoang-san-ban-do");
  if(focusId && layerById[focusId]){
    const g = layerById[focusId]; MAP.fitBounds(g.getBounds(), { maxZoom: 16, padding: [40, 40] }); setTimeout(() => g.openPopup(), 300); focusId = null;
  } else if(!drawMines._fitted){ const b = mineLayer.getBounds(); if(b.isValid()) MAP.fitBounds(b); drawMines._fitted = true; }
  drawVertexLabels();
}
function drawVertexLabels(){
  if(!vxLayer) return; vxLayer.clearLayers();
  if(MAP.getZoom() < 15) return;
  const b = MAP.getBounds(); let n = 0;
  Object.keys(layerById).forEach(id => {
    DB.byId[id].parts.forEach(p => { if(p.kieu !== "vung") return; p.pts.forEach(q => {
      if(n > 400 || !b.contains([q.lat, q.lon])) return; n++;
      L.circleMarker([q.lat, q.lon], { radius: 3, color: "#fff", weight: 1, fillColor: "#111", fillOpacity: 1, interactive: false })
        .bindTooltip(esc(q.ten), { permanent: true, direction: "right", className: "vx", offset: [4, 0] }).addTo(vxLayer);
    }); });
  });
}

// ---------------- Rà soát dữ liệu ----------------
const CB_TEN = { ngoai_tinh:"Tọa độ ngoài phạm vi tỉnh / lỗi gõ số", tu_cat:"Ranh giới tự cắt (thứ tự điểm đảo)", lech_dien_tich:"Diện tích tính lệch Biểu > 10%",
  thieu_diem:"Chỉ có 2 điểm, chưa khép vùng", thieu_toa_do:"Thiếu / tọa độ không hợp lệ", sai_xa:"Xã ghi trong Biểu khác vị trí tọa độ" };
function renderReview(){
  const el = $("#view-review");
  const groups = {};
  DB.mines.forEach(m => m.canhBao.forEach(c => (groups[c.loai] = groups[c.loai] || []).push({ m, c })));
  const ov = getOverlaps().map(p => [DB.byId[p[0]], DB.byId[p[1]]]).filter(p => p[0].pl !== "5H" && p[1].pl !== "5H");
  const order = ["ngoai_tinh", "tu_cat", "thieu_toa_do", "lech_dien_tich", "thieu_diem", "sai_xa"];
  el.innerHTML = `<div class="panel"><h2>Rà soát dữ liệu tọa độ trong Biểu</h2>
    <p class="muted small">Kiểm tra tự động: tọa độ ngoài phạm vi tỉnh (thường do gõ thiếu/thừa chữ số), ranh giới tự cắt, diện tích tính từ tọa độ lệch so với Biểu,
    xã ghi trong Biểu khác xã chứa tọa độ (theo địa giới 75 xã, phường), các khu vực có ranh giới chồng lấn nhau (không tính PL 5H). Kết quả để rà soát, đối chiếu hồ sơ gốc — không tự sửa dữ liệu.</p>
    <div class="kpis">${order.map(k => `<div class="kpi ${groups[k] ? "warn" : ""}"><div class="v">${(groups[k] || []).length}</div><div class="l">${CB_TEN[k]}</div></div>`).join("")}
      <div class="kpi ${ov.length ? "warn" : ""}"><div class="v">${ov.length}</div><div class="l">Cặp khu vực chồng lấn ranh giới</div></div></div>
    <button class="btn" id="r-xlsx">Xuất Excel kết quả rà soát</button></div>
    ${order.filter(k => groups[k]).map(k => `<div class="panel"><h2>${CB_TEN[k]} (${groups[k].length})</h2><div class="tbl-wrap" style="max-height:420px"><table class="t">
      <tr><th>PL</th><th>TT</th><th>Tên mỏ</th><th>Nội dung</th><th>Dòng Excel</th></tr>
      ${groups[k].map(({ m, c }) => `<tr class="click" data-id="${m.id}"><td>${m.pl}</td><td>${m.sectionCode ? m.sectionCode + "." : ""}${m.tt}</td><td>${esc(m.ten)}</td><td>${esc(c.msg)}</td><td class="small muted">${esc(m.sheet)} · ${m.row}</td></tr>`).join("")}</table></div></div>`).join("")}
    <div class="panel"><h2>Khu vực chồng lấn ranh giới (${ov.length})</h2>${ov.length ? `<div class="tbl-wrap" style="max-height:420px"><table class="t"><tr><th>Khu vực 1</th><th>Khu vực 2</th></tr>
      ${ov.map(p => `<tr>${p.map(m => `<td><a class="lnk" data-open="${m.id}">${m.pl}.${m.sectionCode ? m.sectionCode + "." : ""}${m.tt}</a> ${esc(m.ten)}</td>`).join("")}</tr>`).join("")}</table></div>` : '<p class="muted">Không có.</p>'}</div>`;
  $$("tr[data-id]", el).forEach(r => r.onclick = () => openDetail(r.dataset.id));
  $$("[data-open]", el).forEach(a => a.onclick = () => openDetail(a.dataset.open));
  $("#r-xlsx").onclick = () => withXlsx(() => {
    const wb = XLSX.utils.book_new();
    const rows = [["Phụ lục", "Mục", "TT", "Tên mỏ", "Loại cảnh báo", "Nội dung", "Sheet", "Dòng"]];
    order.forEach(k => (groups[k] || []).forEach(({ m, c }) => rows.push([m.pl, m.sectionCode, m.tt, m.ten, CB_TEN[k], c.msg, m.sheet, m.row])));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Canh bao");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["PL 1", "TT 1", "Khu vực 1", "PL 2", "TT 2", "Khu vực 2"]].concat(ov.map(p => [p[0].pl, p[0].tt, p[0].ten, p[1].pl, p[1].tt, p[1].ten]))), "Chong lan");
    XLSX.writeFile(wb, "ra-soat-mo-khoang-san-" + today() + ".xlsx");
  });
}

// ---------------- Xuất ----------------
function exportKmz(list, name){
  list = list.filter(m => m.parts.length);
  if(!list.length){ toast("Không có mỏ nào có tọa độ để xuất", true); return; }
  const theoDoi = {}; list.forEach(m => theoDoi[m.id] = { tinhTrang: tinhTrang(m) });
  const bytes = K.buildKmz(list, { ten: list.length === 1 ? list[0].ten : "Mỏ khoáng sản tỉnh Sơn La (" + list.length + ")", colors: COLORS, theoDoi, diemGoc: true });
  download(name + ".kmz", new Blob([bytes], { type: "application/vnd.google-earth.kmz" }));
  toast("Đã tạo KMZ " + list.length + " mỏ/điểm — mở bằng Google Earth, QGIS hoặc tải lên Google My Maps");
}
function withXlsx(fn){ loadLib("XLSX").then(fn).catch(e => toast(e.message, true)); }
function exportExcel(list){
  withXlsx(() => {
    const wb = XLSX.utils.book_new();
    const a = [["Mã", "Phụ lục", "Mục", "TT", "Tên mỏ, vị trí", "Xã (Biểu)", "Xã (theo tọa độ)", "Loại khoáng sản", "Quy hoạch", "DT Biểu (ha)", "DT tính (ha)",
      "Tình trạng", "Tổ chức", "Giấy phép", "Ngày cấp", "Thời hạn", "Công suất/trữ lượng", "Ghi chú Biểu", "Ghi chú theo dõi", "Vĩ độ tâm", "Kinh độ tâm", "Cảnh báo"]];
    list.forEach(m => { const t = tdOf(m); a.push([m.id, m.pl, m.sectionCode, m.tt, m.ten, m.xaText, (m.xaBanDo || []).join("; "), m.loai, m.secKind, m.dienTichBieu, m.dienTichTinh,
      tinhTrang(m), t.toChuc || "", t.giayPhep || "", t.ngayCap || "", t.thoiHan || "", t.congSuat || "", m.ghiChu, t.ghiChu || "", m.tam ? m.tam[0] : "", m.tam ? m.tam[1] : "", m.canhBao.map(c => c.msg).join("; ")]); });
    const ws = XLSX.utils.aoa_to_sheet(a); ws["!cols"] = [{ wch: 10 }, { wch: 5 }, { wch: 5 }, { wch: 5 }, { wch: 50 }, { wch: 24 }, { wch: 24 }, { wch: 20 }];
    XLSX.utils.book_append_sheet(wb, ws, "Danh muc mo");
    const b = [["Mã", "Tên mỏ", "Khu", "Điểm", "X (VN-2000)", "Y (VN-2000)", "Vĩ độ (WGS84)", "Kinh độ (WGS84)"]];
    list.forEach(m => m.parts.forEach(p => p.pts.forEach(pt => b.push([m.id, m.ten, p.label, pt.ten, pt.x, pt.y, pt.lat, pt.lon]))));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(b), "Toa do diem goc");
    XLSX.writeFile(wb, "danh-muc-mo-khoang-san-" + today() + ".xlsx");
  });
}

// ---------------- Công cụ: tạo KMZ từ bảng tọa độ ----------------
let TOOL_MAP = null, toolLayer = null;
function ktt(){ const v = $("#t-ktt").value; return v === "khac" ? K.parseNum($("#t-ktt2").value) : Number(v); }
function renderTool(){
  const el = $("#view-tool");
  if(el.dataset.ready){ if(TOOL_MAP) setTimeout(() => TOOL_MAP.invalidateSize(), 50); return; }
  el.dataset.ready = 1;
  const kttOpt = [[103, "103°00' (Điện Biên, Lai Châu)"], [104, "104°00' (Sơn La)"], [104.5, "104°30'"], [104.75, "104°45' (Lào Cai, Yên Bái)"], [105, "105°00'"], [105.5, "105°30'"], [106, "106°00' (Hòa Bình)"], [106.5, "106°30'"], [107, "107°00'"], [107.75, "107°45'"], [108.5, "108°30'"]];
  el.innerHTML = `<div class="grid g2">
  <div class="panel"><h2>Tạo ranh giới KMZ từ tọa độ điểm góc</h2>
    <p class="muted small">Dán bảng tọa độ từ Word/Excel/PDF (mỗi dòng: <b>tên điểm, X, Y</b> — cách nhau bằng Tab, dấu chấm phẩy hoặc khoảng trắng; số kiểu 2.356.109,25 hoặc 2356109.25 đều được).
    Dòng chữ không có số (ví dụ “Khu 2”) sẽ mở một khu mới. X là tọa độ Bắc (~2,3 triệu), Y là tọa độ Đông (~0,5 triệu); nếu gõ đảo hai cột, công cụ tự nhận ra.</p>
    <div class="form">
      <label class="full">Tên khu vực<input id="t-ten" value="Khu vực mỏ"></label>
      <label>Kinh tuyến trục<select id="t-ktt">${kttOpt.map(o => `<option value="${o[0]}"${o[0] === 104 ? " selected" : ""}>${o[1]}</option>`).join("")}<option value="khac">Khác...</option></select></label>
      <label>Kinh tuyến trục khác (độ thập phân)<input id="t-ktt2" placeholder="vd 105,25" disabled></label>
      <label>Múi chiếu<select id="t-mui"><option value="0.9999">Múi 3° (k = 0,9999)</option><option value="0.9996">Múi 6° (k = 0,9996)</option></select></label>
    </div>
    <textarea class="coords" id="t-in" spellcheck="false" placeholder="Khu 1&#10;1	2356109	500306&#10;2	2356158	500318&#10;3	2356114	500416&#10;4	2356166	500479"></textarea>
    <div class="row" style="margin-top:8px"><button class="btn primary" id="t-kmz">Tải KMZ</button><button class="btn" id="t-kml">Tải KML</button><button class="btn" id="t-copy">Sao chép bảng WGS84</button></div>
    <div id="t-out" style="margin-top:10px"></div>
  </div>
  <div class="panel"><h2>Xem trước</h2><div id="tool-map"></div>
    <h3>Đổi 1 điểm WGS84 → VN-2000</h3>
    <div class="row"><input id="t-lat" placeholder="Vĩ độ, vd 21.3270" style="width:150px"><input id="t-lon" placeholder="Kinh độ, vd 103.9150" style="width:150px"><button class="btn sm" id="t-rev">Đổi</button><span id="t-rev-out" class="small"></span></div>
    <p class="muted small">Tham số chuyển đổi: elipxoit WGS-84, phép chiếu UTM (TM), 7 tham số VN-2000 → WGS84 theo Quyết định 05/2007/QĐ-BTNMT
    (ΔX = −191,90441429 m; ΔY = −39,30318279 m; ΔZ = −111,45032835 m; ωx = −0,00928836″; ωy = 0,01975479″; ωz = −0,00427372″; k = 0,252906278 ppm). Sai số so với thư viện PROJ dưới 1 cm.</p>
  </div></div>`;
  const update = () => toolUpdate();
  ["#t-in", "#t-ten", "#t-ktt2"].forEach(s => $(s).addEventListener("input", update));
  ["#t-ktt", "#t-mui"].forEach(s => $(s).addEventListener("change", () => { $("#t-ktt2").disabled = $("#t-ktt").value !== "khac"; update(); }));
  $("#t-kmz").onclick = () => { const m = toolMine(); if(m) download(slug(m.ten) + ".kmz", new Blob([K.buildKmz([m], { ten: m.ten, diemGoc: true })])); };
  $("#t-kml").onclick = () => { const m = toolMine(); if(m) download(slug(m.ten) + ".kml", K.buildKml([m], { ten: m.ten, diemGoc: true }), "application/vnd.google-earth.kml+xml"); };
  $("#t-copy").onclick = () => { const m = toolMine(); if(!m) return;
    navigator.clipboard.writeText(["Khu\tĐiểm\tX\tY\tVĩ độ\tKinh độ"].concat(m.parts.flatMap(p => p.pts.map(q => [p.label, q.ten, q.x, q.y, q.lat.toFixed(8), q.lon.toFixed(8)].join("\t")))).join("\n")).then(() => toast("Đã sao chép")); };
  $("#t-rev").onclick = () => {
    const lat = K.parseNum($("#t-lat").value), lon = K.parseNum($("#t-lon").value);
    if(!isFinite(lat) || !isFinite(lon)){ $("#t-rev-out").textContent = "Nhập vĩ độ, kinh độ dạng số thập phân"; return; }
    const xy = K.wgs84ToVn2000(lat, lon, { lon0: ktt(), k0: Number($("#t-mui").value) });
    $("#t-rev-out").innerHTML = `X = <b>${fmt(xy[0], 3)}</b>; Y = <b>${fmt(xy[1], 3)}</b> <span class="muted">(KTT ${String(ktt()).replace(".", ",")}°)</span>`;
  };
  loadLib("L").then(() => {
    TOOL_MAP = L.map("tool-map").setView([21.2, 104.0], 9);
    L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}", { maxZoom: 19, attribution: "Esri" }).addTo(TOOL_MAP);
    L.tileLayer("https://server.arcgisonline.com/ArcGIS/rest/services/Reference/World_Boundaries_and_Places/MapServer/tile/{z}/{y}/{x}", { maxZoom: 19 }).addTo(TOOL_MAP);
    toolUpdate();
  }).catch(e => $("#tool-map").innerHTML = `<div class="empty">${esc(e.message)}</div>`);
}
function toolMine(silent){
  const parts = K.parseCoordText($("#t-in").value), lon0 = ktt();
  if(!parts.length){ if(!silent) toast("Chưa có dòng tọa độ hợp lệ", true); return null; }
  if(!isFinite(lon0)){ if(!silent) toast("Kinh tuyến trục không hợp lệ", true); return null; }
  const m = { id: "TOOL", pl: "", tt: "", ten: $("#t-ten").value.trim() || "Khu vực", section: "", loai: "Ranh giới", xa: [], xaText: "",
    dienTichBieu: null, ghiChu: "", tinhTrangBieu: "", canhBao: [], parts: parts.map(p => ({ label: p.label, dienTich: null, pts: p.pts })) };
  return K.finalizeMine(m, { lon0, k0: Number($("#t-mui").value) });
}
function toolUpdate(){
  const m = toolMine(true), out = $("#t-out");
  if(toolLayer && TOOL_MAP){ TOOL_MAP.removeLayer(toolLayer); toolLayer = null; }
  if(!m){ out.innerHTML = ""; return; }
  out.innerHTML = m.canhBao.filter(c => c.loai !== "ngoai_tinh" || Math.abs(ktt() - 104) < 0.01).map(c => `<div class="alert warn">${esc(c.msg)}</div>`).join("") +
    `<p><b>${m.parts.length} khu · ${m.parts.reduce((s, p) => s + p.pts.length, 0)} điểm${m.dienTichTinh != null ? " · diện tích " + fmt(m.dienTichTinh, 4) + " ha" : ""}</b></p>` +
    m.parts.map(p => `<p class="small"><b>${esc(p.label || "Ranh giới")}</b>${p.dienTichTinh != null ? " — " + fmt(p.dienTichTinh, 4) + " ha" : ""}</p><table class="t"><tr><th>Điểm</th><th class="num">X</th><th class="num">Y</th><th class="num">Vĩ độ</th><th class="num">Kinh độ</th></tr>
      ${p.pts.map(q => `<tr><td>${esc(q.ten)}</td><td class="num">${fmt(q.x, 3)}</td><td class="num">${fmt(q.y, 3)}</td><td class="num">${q.lat.toFixed(7)}</td><td class="num">${q.lon.toFixed(7)}</td></tr>`).join("")}</table>`).join("");
  if(TOOL_MAP){
    toolLayer = L.featureGroup();
    m.parts.forEach(p => {
      if(p.kieu === "vung") L.polygon(p.pts.map(q => [q.lat, q.lon]), { color: "#ffcc00", weight: 2, fillOpacity: 0.2 }).addTo(toolLayer);
      p.pts.forEach(q => L.circleMarker([q.lat, q.lon], { radius: 4, color: "#fff", weight: 1, fillColor: "#d1495b", fillOpacity: 1 })
        .bindTooltip(esc(q.ten), { permanent: true, direction: "right", className: "vx" }).addTo(toolLayer));
    });
    toolLayer.addTo(TOOL_MAP); TOOL_MAP.fitBounds(toolLayer.getBounds(), { maxZoom: 17, padding: [30, 30] });
  }
}

// ---------------- Dữ liệu: nhập Biểu, sao lưu ----------------
function renderData(){
  const el = $("#view-data"), custom = !!lsGet(LS_RAW, null);
  el.innerHTML = `<div class="grid g2">
  <div class="panel"><h2>Biểu Excel nguồn</h2>
    <p>Đang dùng: <b>${esc(RAW.nguon || "")}</b> (${esc(RAW.ngay || "")}) ${custom ? '<span class="chip warn">bản nhập trên máy này</span>' : '<span class="chip ok">bản nhúng sẵn</span>'}</p>
    <p class="muted small">Nhập lại Biểu khi có bản cập nhật. Biểu cần giữ cấu trúc các phụ lục hiện hành: hàng tiêu đề có “Thứ tự/TT”, cột “Tên mỏ…”, cột tọa độ “VN-2000…” (X, Y),
    các khu ghi “Khu …” ở cột tên điểm. Mã mỏ = phụ lục-mục-thứ tự, nên thông tin theo dõi vẫn giữ nếu thứ tự không đổi.</p>
    <div class="row"><input type="file" id="d-file" accept=".xlsx,.xls"> ${custom ? '<button class="btn" id="d-reset">Dùng lại bản nhúng sẵn</button>' : ""}</div>
    <div id="d-preview"></div>
  </div>
  <div class="panel"><h2>Theo dõi quản lý (lưu trên trình duyệt này)</h2>
    <p>${Object.keys(TD).length} mỏ đã có thông tin theo dõi.</p>
    <p class="muted small">Dữ liệu theo dõi lưu ở bộ nhớ trình duyệt (localStorage). Sao lưu định kỳ ra tệp JSON; khôi phục trên máy khác bằng nút “Khôi phục”.</p>
    <div class="row"><button class="btn" id="d-bak">Sao lưu theo dõi (JSON)</button><label class="btn">Khôi phục<input type="file" id="d-res" accept=".json" hidden></label></div>
    <h3>Xuất toàn bộ</h3>
    <div class="row"><button class="btn primary" id="d-kmz">KMZ toàn bộ mỏ</button><button class="btn" id="d-kmz-loai">KMZ nhóm theo loại khoáng sản</button><button class="btn" id="d-xlsx">Excel danh mục + tọa độ WGS84</button></div>
  </div></div>`;
  $("#d-file").onchange = e => { const f = e.target.files[0]; if(f) importExcel(f); };
  if(custom) $("#d-reset").onclick = () => { if(!confirm("Bỏ Biểu đã nhập trên máy này, dùng lại bản nhúng sẵn?")) return; localStorage.removeItem(LS_RAW); RAW = KS_RAW; loadDb(); toast("Đã dùng lại bản nhúng sẵn"); renderData(); };
  $("#d-bak").onclick = () => download("theo-doi-mo-khoang-san-" + today() + ".json", JSON.stringify({ loai: "ks_theo_doi", ngay: today(), data: TD }, null, 1), "application/json");
  $("#d-res").onchange = e => { const f = e.target.files[0]; if(!f) return; f.text().then(t => {
    const j = JSON.parse(t); if(!j || j.loai !== "ks_theo_doi" || typeof j.data !== "object") throw new Error("Tệp không phải bản sao lưu theo dõi mỏ");
    const n = Object.keys(j.data).length;
    if(!confirm("Khôi phục " + n + " mỏ có thông tin theo dõi? Thông tin hiện có của các mỏ trùng mã sẽ bị thay.")) return;
    Object.assign(TD, j.data); lsSet(LS_TD, TD); toast("Đã khôi phục " + n + " mỏ"); renderData();
  }).catch(err => toast(err.message, true)); };
  $("#d-kmz").onclick = () => exportKmz(DB.mines, "mo-khoang-san-son-la-" + today());
  $("#d-kmz-loai").onclick = () => { const list = DB.mines.filter(m => m.parts.length); const theoDoi = {}; list.forEach(m => theoDoi[m.id] = { tinhTrang: tinhTrang(m) });
    download("mo-khoang-san-theo-loai-" + today() + ".kmz", new Blob([K.buildKmz(list, { ten: "Mỏ khoáng sản tỉnh Sơn La — theo loại", nhomTheo: "loai", colors: COLORS, theoDoi, diemGoc: true })])); };
  $("#d-xlsx").onclick = () => exportExcel(DB.mines);
}
function importExcel(file){
  withXlsx(() => file.arrayBuffer().then(buf => {
    const wb = XLSX.read(buf, { type: "array" });
    const raw = { nguon: file.name, ngay: today(), sheets: wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true }) })) };
    const r = K.parseWorkbook(raw.sheets);
    const lost = Object.keys(TD).filter(id => !r.mines.some(m => m.id === id));
    $("#d-preview").innerHTML = `<div class="alert info">Đọc được ${r.mines.length} khu vực mỏ/điểm từ ${r.phuLuc.length} phụ lục: ${r.phuLuc.map(p => p.code + " (" + p.soMo + ")").join(", ")}.
      ${r.issues.length ? "<br>Bỏ qua: " + r.issues.map(i => esc(i.sheet)).join(", ") : ""}
      ${lost.length ? `<br><b>${lost.length} mỏ đang có thông tin theo dõi không còn mã tương ứng</b> (${lost.slice(0, 8).join(", ")}${lost.length > 8 ? "..." : ""}) — thông tin vẫn giữ trong bản sao lưu.` : ""}</div>
      <button class="btn primary" id="d-apply">Dùng Biểu này</button>`;
    $("#d-apply").onclick = () => { if(!lsSet(LS_RAW, raw)) return; RAW = raw; loadDb(); toast("Đã cập nhật dữ liệu từ " + file.name); renderData(); };
  }).catch(e => toast("Không đọc được tệp Excel: " + e.message, true)));
}

// ---------------- Khởi động ----------------
window.openDetail = openDetail; window.exportKmz = exportKmz; window.renderMap = renderMap;
loadDb();
$$("#tabs button").forEach(b => b.onclick = () => show(b.dataset.view));
$("#drawer-mask").onclick = closeDetail;
document.addEventListener("keydown", e => { if(e.key === "Escape") closeDetail(); });
const startView = (location.hash.match(/^#\/(\w+)/) || [])[1];
show(["overview", "list", "map", "review", "tool", "data"].includes(startView) ? startView : "overview");
