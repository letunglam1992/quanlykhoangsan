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
function toast(msg, err, opt){
  const root = $("#toast-root"); if(!root) return;
  const t = document.createElement("div"); t.className = "toast" + (err ? " error" : "");
  t.innerHTML = `<span>${esc(msg)}</span>` + (opt && opt.actionLabel ? `<button type="button" class="toast-action">${esc(opt.actionLabel)}</button><button type="button" class="toast-close" aria-label="Đóng">✕</button>` : "");
  root.appendChild(t);
  if(opt && opt.actionLabel){ t.querySelector(".toast-action").onclick = () => { t.remove(); opt.onAction(); }; t.querySelector(".toast-close").onclick = () => t.remove(); }
  if(!(opt && opt.duration === 0)) setTimeout(() => t.remove(), err ? 6000 : 3500);
}
function lsGet(k, d){ try{ const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; }catch(e){ return d; } }
function lsSet(k, v){ try{ localStorage.setItem(k, JSON.stringify(v)); return true; }catch(e){ toast("Không lưu được vào bộ nhớ trình duyệt: " + e.message, true); return false; } }
function download(name, data, type){
  const blob = data instanceof Blob ? data : new Blob([data], { type: type || "application/octet-stream" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
}
const slug = s => String(s).normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d").replace(/Đ/g, "D").replace(/[^A-Za-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 60);
const today = () => { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }; // theo giờ máy, không theo UTC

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
  updateShell();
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
const F0 = () => ({ q:"", nh:"", pl:"", sx:"", loai:"", xa:"", sec:"", tt:"", cb:false, han:"" });
// Nhóm danh mục (thẻ đầu trang Danh sách mỏ)
const NHOM = [
  ["", "Tất cả", "13 phụ lục của Biểu", "i-layers", () => true],
  ["pa", "Thăm dò, khai thác", "PL 5A – 5L (trừ 5H)", "i-pickaxe", m => thuocPhuongAn(m)],
  ["bv", "Khoanh định bảo vệ", "PL 5M", "i-mountain", m => m.pl === "5M"],
  ["iv", "Đánh giá tiềm năng", "PL IV", "i-target", m => m.pl === "IV"],
  ["5h", "Đưa ra khỏi QH", "PL 5H", "i-archive", m => m.pl === "5H"]
];
const thuocPhuongAn = m => !["5H", "5M", "IV"].includes(m.pl); // PL 5A–5L, trừ 5H
let F = Object.assign(F0(), lsGet(LS_FILTER, {}));
if(F.pa){ F.nh = "pa"; } delete F.pa; // bộ lọc cũ "pa" -> nhóm
function saveF(){ lsSet(LS_FILTER, F); }
const fold = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[đĐ]/g, "d").toLowerCase().replace(/\s+/g, " ").trim();
function applyFilter(list){
  const q = fold(F.q);
  return list.filter(m => {
    if(F.nh){ const g = NHOM.find(n => n[0] === F.nh); if(g && !g[4](m)) return false; }
    if(F.pl && m.pl !== F.pl) return false;
    if(F.sx && m.section !== F.sx) return false;
    if(F.loai && m.loai !== F.loai) return false;
    if(F.xa && !m.xa.concat(m.xaBanDo || []).some(x => xaChuan(x) === F.xa)) return false;
    if(F.sec && m.secKind !== F.sec) return false;
    if(F.tt === "Chưa cập nhật"){ if(tdOf(m).tinhTrang || m.pl === "5H") return false; }
    else if(F.tt && tinhTrang(m) !== F.tt) return false;
    if(F.cb && !m.canhBao.length) return false;
    if(F.han){ const d = hanGiayPhep(m); if(d == null || (F.han === "het" ? d >= 0 : (d < 0 || d > HAN_SAP))) return false; }
    if(q && !fold(m.id + " " + m.ten + " " + m.xaText + " " + m.xa.join(" ") + " " + (m.xaBanDo || []).join(" ") + " " + m.loai + " " + m.ghiChu + " " + (tdOf(m).toChuc || "") + " " + (tdOf(m).giayPhep || "")).includes(q)) return false;
    return true;
  });
}
function uniq(arr){ return Array.from(new Set(arr.filter(Boolean))).sort((a, b) => a.localeCompare(b, "vi")); }
const optHtml = (vals, cur, all) => `<option value="">${all}</option>` + vals.map(v => { const k = Array.isArray(v) ? v[0] : v, t = Array.isArray(v) ? v[1] : v; return `<option value="${esc(k)}"${k === cur ? " selected" : ""}>${esc(t)}</option>`; }).join("");
const SEC_KINDS = ["Đã có trong QH tỉnh", "Bổ sung mới", "Đưa ra khỏi QH", "Khác"];
function xaOptions(){ return uniq(DB.mines.flatMap(m => m.xa.concat(m.xaBanDo || [])).map(xaChuan)); }
// Thanh lọc cùng kiểu thanh công cụ danh sách dự án (select không nhãn, có aria-label)
function filterSelects(bo){
  return `${bo === "pl" ? "" : `<select data-f="pl" aria-label="Lọc theo phụ lục">${optHtml(DB.phuLuc.map(p => [p.code, "PL " + p.code + " — " + p.ten]), F.pl, "Tất cả phụ lục")}</select>`}
    <select data-f="loai" aria-label="Lọc theo loại khoáng sản">${optHtml(uniq(DB.mines.map(m => m.loai)), F.loai, "Tất cả loại khoáng sản")}</select>
    <select data-f="xa" aria-label="Lọc theo xã, phường">${optHtml(xaOptions(), F.xa, "Tất cả xã, phường")}</select>
    <select data-f="sec" aria-label="Lọc theo quy hoạch">${optHtml(SEC_KINDS, F.sec, "Tất cả nhóm quy hoạch")}</select>
    <select data-f="tt" aria-label="Lọc theo tình trạng">${optHtml(["Chưa cập nhật"].concat(uniq(DB.mines.map(tinhTrang)).filter(x => x !== "Chưa cập nhật")), F.tt, "Tất cả tình trạng")}</select>
    <label class="chk-inline"><input type="checkbox" data-f="cb"${F.cb ? " checked" : ""}> Có cảnh báo</label>`;
}
const F_LABEL = { pl: v => "Phụ lục " + v, loai: v => v, xa: v => v, sec: v => v, tt: v => v === "Chưa cập nhật" ? "Chưa cập nhật theo dõi" : v, cb: () => "Có cảnh báo dữ liệu", nh: v => (NHOM.find(n => n[0] === v) || ["", v])[1], sx: v => "Mục: " + v, q: v => "Tìm: “" + v + "”", han: v => v === "het" ? "Giấy phép đã hết hạn" : "Giấy phép sắp hết hạn" };
function chipsHtml(){
  const ch = Object.keys(F0()).filter(k => F[k]).map(k => `<span class="filter-chip">${esc(F_LABEL[k](F[k]))}<button type="button" data-chip="${k}" aria-label="Bỏ lọc">✕</button></span>`);
  return ch.join("") + (ch.length > 1 ? `<button type="button" class="btn small" data-f-reset>Bỏ tất cả bộ lọc</button>` : "");
}
function bindFilter(root, rerender){
  $$("[data-f]", root).forEach(el => el.addEventListener("change", () => { F[el.dataset.f] = el.type === "checkbox" ? el.checked : el.value; saveF(); rerender(); }));
  $$("[data-chip]", root).forEach(b => b.onclick = () => { F[b.dataset.chip] = F0()[b.dataset.chip]; if(b.dataset.chip === "q") $("#global-search").value = ""; saveF(); rerender(); });
  $$("[data-f-reset]", root).forEach(b => b.onclick = () => { F = F0(); $("#global-search").value = ""; saveF(); rerender(); });
}
function goList(patch){ F = Object.assign(F0(), patch); $("#global-search").value = F.q; saveF(); show("list"); }

// ---------------- Khung trang ----------------
const HAN_SAP = 180; // số ngày cảnh báo giấy phép sắp hết hạn
const PAGE_META = {
  overview: ["Tổng quan điều hành", "Tình hình quản lý mỏ khoáng sản", "Theo dõi quy hoạch, cấp phép, thời hạn giấy phép và chất lượng dữ liệu tọa độ."],
  list:     ["Danh mục", "Danh sách mỏ khoáng sản", "Lọc, sắp xếp, xem chi tiết từng khu vực mỏ và xuất Excel, KMZ."],
  license:  ["Theo dõi", "Giấy phép và thời hạn", "Giấy phép thăm dò, khai thác đã nhập — hết hạn, sắp hết hạn và chưa có thời hạn."],
  map:      ["Bản đồ", "Ranh giới mỏ khoáng sản", "Ranh giới vẽ từ tọa độ điểm góc VN-2000 của Biểu trên nền ảnh vệ tinh và địa giới 75 xã, phường."],
  xa:       ["Địa bàn", "Mỏ khoáng sản theo xã, phường", "Số khu vực mỏ, diện tích và loại khoáng sản trên địa bàn từng xã, phường (theo vị trí tọa độ)."],
  review:   ["Dữ liệu", "Rà soát dữ liệu tọa độ", "Tọa độ ngoài tỉnh, ranh giới tự cắt, diện tích lệch, sai xã, chồng lấn — để đối chiếu hồ sơ gốc."],
  tool:     ["Công cụ", "Tạo ranh giới KMZ từ tọa độ", "Dán bảng tọa độ VN-2000 từ Word, Excel, PDF — xem trước trên bản đồ và tải KMZ/KML."],
  data:     ["Dữ liệu", "Biểu nguồn và sao lưu", "Nhập Biểu Excel mới, sao lưu và khôi phục thông tin theo dõi, xuất toàn bộ."]
};
let current = "overview";
function show(v){
  if(!PAGE_META[v]) v = "overview";
  current = v; if(location.hash !== "#/" + v) history.replaceState(null, "", "#/" + v);
  $$(".tab-btn[data-view]").forEach(b => { const on = b.dataset.view === v; b.classList.toggle("active", on); on ? b.setAttribute("aria-current", "page") : b.removeAttribute("aria-current"); });
  $$(".view").forEach(s => s.classList.toggle("active", s.id === "view-" + v));
  const m = PAGE_META[v];
  $("#page-head").innerHTML = `<div class="page-eyebrow">${m[0]}</div><h2>${m[1]}</h2><p>${m[2]}</p>`;
  setSideOpen(false);
  render();
}
function render(){
  ({ overview:renderOverview, list:renderList, license:renderLicense, map:renderMap, xa:renderXa, review:renderReview, tool:renderTool, data:renderData })[current]();
}
function updateShell(){
  const M = DB.mines;
  $("#app-summary").textContent = fmtInt(M.length) + " khu vực mỏ, điểm khoáng sản · " + fmt(sumDt(M.filter(m => m.pl !== "5H")), 1) + " ha · " + DB.phuLuc.length + " phụ lục";
  $("#app-source").innerHTML = `<svg class="ic ic-sm"><use href="#i-file-text"/></svg>${esc(RAW.nguon || "Biểu Excel")}`;
  $("#side-src").textContent = "Nguồn: " + (RAW.nguon || "Biểu Excel") + (RAW.ngay ? " · " + RAW.ngay : "");
  const cb = M.filter(m => m.canhBao.length).length;
  const rc = $("#review-count"); rc.textContent = cb; rc.hidden = !cb;
  updateLicenseCount();
}
function updateLicenseCount(){
  const n = DB.mines.filter(m => { const d = hanGiayPhep(m); return d != null && d <= HAN_SAP; }).length;
  const el = $("#license-count"); el.textContent = n; el.hidden = !n;
}
function setSideOpen(open){
  $("#side-nav").classList.toggle("is-open", open); $("#side-backdrop").hidden = !open;
  $("#side-toggle").setAttribute("aria-expanded", open ? "true" : "false");
}
function setTheme(t){
  document.documentElement.setAttribute("data-theme", t);
  try{ localStorage.setItem("ks_theme", t); }catch(e){}
  $("#btn-theme").innerHTML = `<svg class="ic"><use href="#${t === "dark" ? "i-sun" : "i-moon"}"/></svg>`;
}
const icon = (id, cls) => `<svg class="ic${cls ? " " + cls : ""}"><use href="#${id}"/></svg>`;
const fmtDate = s => { if(!s) return ""; const p = String(s).split("-"); return p.length === 3 ? p[2] + "/" + p[1] + "/" + p[0] : s; };
const maHien = m => m.pl + "." + (m.sectionCode ? m.sectionCode + "." : "") + m.tt;
function activate(el, fn){ el.addEventListener("click", fn); el.addEventListener("keydown", e => { if(e.key === "Enter" || e.key === " "){ e.preventDefault(); fn(); } }); }
// lớp màu trạng thái dùng bộ status-pill của phần mềm dự án
function ttClass(t){
  if(/khai thác|thăm dò|đấu giá/i.test(t) && !/tạm dừng|chưa/i.test(t)) return "xong";
  if(/lập hồ sơ|tạm dừng/i.test(t)) return "dang";
  if(/đóng cửa|đưa ra khỏi/i.test(t)) return "trehan";
  return "chua";
}

// ---------------- Tổng quan ----------------
function groupBy(list, fn){ const g = {}; list.forEach(m => { [].concat(fn(m)).forEach(k => { if(!k) return; (g[k] = g[k] || []).push(m); }); }); return g; }
// Diện tích quản lý: theo Biểu; Biểu không ghi (vd PL 5B) thì lấy diện tích tính từ tọa độ (trừ mỏ có tọa độ lỗi)
const dtQL = m => m.dienTichBieu != null ? m.dienTichBieu : (m.dienTichTinh != null && !m.canhBao.some(c => c.loai === "ngoai_tinh") ? m.dienTichTinh : 0);
const sumDt = list => list.reduce((s, m) => s + dtQL(m), 0);
let ovMetric = lsGet("ks_ov_metric", "count");
function funnelHtml(rows, attr){
  const val = r => ovMetric === "dt" ? r.dt : r.n;
  const max = Math.max(1, ...rows.map(val));
  return `<div class="funnel">${rows.map(r => `<div class="funnel-row" ${attr}='${esc(JSON.stringify(r.go))}' role="button" tabindex="0" title="${esc(r.label)}">
      <div class="funnel-label">${r.color ? `<span class="dot" style="background:${r.color}"></span>` : ""}${esc(r.label)}</div>
      <div class="funnel-bar"><div style="width:${Math.max(val(r) ? 3 : 0, val(r) / max * 100)}%; background:${r.color || "var(--accent)"};"></div></div>
      <div class="funnel-val"><strong>${ovMetric === "dt" ? fmt(r.dt, 1) : r.n}</strong> ${ovMetric === "dt" ? "ha" : "mỏ"}<br><span>${ovMetric === "dt" ? r.n + " mỏ" : fmt(r.dt, 1) + " ha"}</span></div>
    </div>`).join("")}</div>`;
}
function renderOverview(){
  const M = DB.mines, el = $("#view-overview");
  const vung = M.filter(m => m.kieu === "vung"), diem = M.filter(m => m.kieu === "diem"), khong = M.filter(m => m.kieu === "khong");
  const quyHoach = M.filter(thuocPhuongAn);
  const loiToaDo = M.filter(m => m.canhBao.some(c => c.loai === "ngoai_tinh" || c.loai === "tu_cat"));
  const canhBao = M.filter(m => m.canhBao.length);
  const ov = getOverlaps().filter(p => DB.byId[p[0]].pl !== "5H" && DB.byId[p[1]].pl !== "5H");
  const chuaTT = M.filter(m => !tdOf(m).tinhTrang && m.pl !== "5H");
  const coGP = M.filter(m => tdOf(m).thoiHan);
  const hetHan = coGP.filter(m => hanGiayPhep(m) < 0).sort((a, b) => hanGiayPhep(a) - hanGiayPhep(b));
  const sapHet = coGP.filter(m => { const d = hanGiayPhep(m); return d >= 0 && d <= HAN_SAP; }).sort((a, b) => hanGiayPhep(a) - hanGiayPhep(b));
  const daCapPhep = M.filter(m => /đã cấp phép khai thác/i.test(tinhTrang(m)));
  const gl = groupBy(M, m => m.loai);
  const topLoai = Object.keys(gl).sort((a, b) => gl[b].length - gl[a].length);
  const gx = groupBy(M.filter(m => m.pl !== "5H"), m => (m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa.map(xaChuan).filter(Boolean)));
  const topXa = Object.keys(gx).sort((a, b) => gx[b].length - gx[a].length);

  const narrative = [`Biểu quy hoạch có <strong>${fmtInt(M.length)}</strong> khu vực mỏ, điểm khoáng sản thuộc ${DB.phuLuc.length} phụ lục, trong đó ${fmtInt(quyHoach.length)} khu vực thuộc phương án thăm dò, khai thác (PL 5A–5L, trừ 5H) với tổng diện tích ${fmt(sumDt(quyHoach), 1)} ha.`];
  if(loiToaDo.length) narrative.push(`${loiToaDo.length} khu vực có tọa độ sai hoặc ranh giới tự cắt cần đối chiếu hồ sơ gốc.`);
  if(hetHan.length || sapHet.length) narrative.push(`${hetHan.length} giấy phép đã hết hạn, ${sapHet.length} giấy phép còn dưới ${HAN_SAP} ngày.`);
  else if(!coGP.length) narrative.push("Chưa nhập thông tin giấy phép cho mỏ nào — cập nhật ở mục “Theo dõi quản lý” trong chi tiết từng mỏ để hệ thống cảnh báo thời hạn.");

  const focus = [];
  if(hetHan.length) focus.push({ tone:"overdue", label:"Giấy phép hết hạn", title:`${hetHan.length} giấy phép đã hết hạn`, detail: hetHan.slice(0, 2).map(m => esc(m.ten)).join("; ") + (hetHan.length > 2 ? "…" : ""), btn:"Xem danh sách", action:"lic:het" });
  if(loiToaDo.length) focus.push({ tone:"overdue", label:"Lỗi tọa độ", title:`${loiToaDo.length} khu vực có tọa độ sai, ranh giới tự cắt`, detail: loiToaDo.slice(0, 2).map(m => esc(maHien(m) + " " + m.ten)).join("; ") + (loiToaDo.length > 2 ? "…" : ""), btn:"Rà soát", action:"review" });
  if(sapHet.length) focus.push({ tone:"upcoming", label:"Sắp hết hạn", title:`${sapHet.length} giấy phép còn ≤ ${HAN_SAP} ngày`, detail:"Đôn đốc tổ chức, cá nhân lập hồ sơ gia hạn hoặc đóng cửa mỏ.", btn:"Xem danh sách", action:"lic:sap" });
  if(ov.length) focus.push({ tone:"upcoming", label:"Chồng lấn ranh giới", title:`${ov.length} cặp khu vực chồng lấn nhau`, detail:"Ranh giới các khu vực trong Biểu giao nhau — kiểm tra lại tọa độ hoặc phạm vi quy hoạch.", btn:"Xem các cặp", action:"review" });
  if(chuaTT.length) focus.push({ tone:"unknown", label:"Chưa cập nhật", title:`${chuaTT.length}/${M.length} mỏ chưa cập nhật tình trạng quản lý`, detail:"Nhập tình trạng, tổ chức, giấy phép và thời hạn để theo dõi.", btn:"Cập nhật", action:"chuatt" });

  const kpi = o => `<div class="kpi-card k-${o.tone} clickable-insight" data-action="${o.action}" role="button" tabindex="0" title="${esc(o.title || "")}">
      <div class="kpi-head"><span class="kpi-badge">${icon(o.icon)}</span><span class="kpi-label">${o.label}</span></div>
      <div class="kpi-value">${o.value}</div><div class="kpi-sub">${o.sub}</div></div>`;
  const licRow = m => { const d = hanGiayPhep(m); return `<div class="alert-item queue-item" data-id="${m.id}" role="button" tabindex="0">
      <div class="q-main"><div class="q-title"><span class="q-kind">${m.pl}</span>${esc(m.ten)}</div><div class="q-sub">${esc([tdOf(m).toChuc, tdOf(m).giayPhep].filter(Boolean).join(" · ") || m.loai)}</div></div>
      <span class="due-pill ${d < 0 ? "late" : "soon"}">${d < 0 ? "Quá " + (-d) + " ngày" : "Còn " + d + " ngày"} · ${fmtDate(tdOf(m).thoiHan)}</span></div>`; };

  // Tình trạng theo dõi: đã nhập thì lấy đã nhập; chưa nhập thì "Chưa cập nhật" (cùng tiêu chí với thẻ chỉ số), PL 5H là đưa ra khỏi quy hoạch
  const ttTheoDoi = m => tdOf(m).tinhTrang || (m.pl === "5H" ? "Đưa ra khỏi quy hoạch" : "Chưa cập nhật");
  const ttGroups = groupBy(M, ttTheoDoi);
  const ttRows = Object.keys(ttGroups).sort((a, b) => ttGroups[b].length - ttGroups[a].length);
  const ttColor = t => ({ xong:"var(--st-done)", dang:"var(--st-warn)", trehan:"var(--st-late)", chua:"var(--st-none)" })[ttClass(t)];

  const insights = [];
  if(topLoai.length) insights.push({ level:"", text:`Nhiều nhất là <strong>${esc(topLoai[0])}</strong> (${gl[topLoai[0]].length} khu vực, ${fmt(sumDt(gl[topLoai[0]]), 1)} ha)${topLoai[1] ? `, tiếp theo ${esc(topLoai[1])} (${gl[topLoai[1]].length})` : ""}.`, go:{ loai: topLoai[0] } });
  if(topXa.length) insights.push({ level:"", text:`Xã, phường có nhiều mỏ nhất: <strong>${esc(topXa[0])}</strong> (${gx[topXa[0]].length} khu vực)${topXa[1] ? `, ${esc(topXa[1])} (${gx[topXa[1]].length})` : ""}.`, go:{ xa: topXa[0] } });
  if(khong.length) insights.push({ level:"warn", text:`${khong.length} khu vực trong Biểu chưa có tọa độ — chưa thể hiện trên bản đồ.`, go:{ q:"" }, action:"review" });
  const lech = M.filter(m => m.canhBao.some(c => c.loai === "lech_dien_tich"));
  if(lech.length) insights.push({ level:"warn", text:`${lech.length} khu vực có diện tích tính từ tọa độ lệch trên 10% so với Biểu.`, action:"review" });
  const saiXa = M.filter(m => m.canhBao.some(c => c.loai === "sai_xa"));
  if(saiXa.length) insights.push({ level:"warn", text:`${saiXa.length} khu vực ghi xã trong Biểu khác với xã chứa tọa độ (theo địa giới 75 xã, phường).`, action:"review" });
  if(daCapPhep.length) insights.push({ level:"good", text:`${daCapPhep.length} mỏ đã được cấp phép khai thác.`, go:{ tt:"Đã cấp phép khai thác" } });
  if(!insights.length) insights.push({ level:"good", text:"Chưa phát hiện vấn đề nổi bật." });

  el.innerHTML = `
    <section class="card focus-card">
      <div class="focus-head"><div><h3 class="card-title">Cần chú ý</h3><p class="card-sub">${narrative.join(" ")}</p></div></div>
      ${focus.length ? `<div class="focus-list">${focus.slice(0, 3).map(f => `<div class="focus-issue" data-tone="${f.tone}">
          <div class="focus-label">${f.label}</div><div class="focus-title">${f.title}</div><div class="focus-detail">${f.detail}</div>
          <button type="button" class="clickable-insight" data-action="${f.action}">${f.btn}</button></div>`).join("")}</div>` : `<div class="focus-empty">Không có vấn đề nổi bật cần xử lý.</div>`}
      <div class="focus-note">Dữ liệu: ${esc(RAW.nguon || "Biểu Excel")}${RAW.ngay ? " (" + esc(RAW.ngay) + ")" : ""} · thông tin theo dõi lưu trên trình duyệt này</div>
    </section>

    <div class="kpi-row">
      <div class="section-label">Chỉ số điều hành</div>
      ${kpi({ action:"list", tone:"total", icon:"i-layers", label:"Khu vực mỏ, điểm khoáng sản", value: fmtInt(M.length), sub:`${DB.phuLuc.length} phụ lục · ${fmt(sumDt(M.filter(m => m.pl !== "5H")), 1)} ha`, title:"Mở danh sách mỏ" })}
      ${kpi({ action:"quyhoach", tone:"done", icon:"i-pickaxe", label:"Phương án thăm dò, khai thác", value: fmtInt(quyHoach.length), sub:`${fmt(sumDt(quyHoach), 1)} ha · PL 5A–5L, trừ 5H`, title:"Lọc các khu vực trong phương án" })}
      ${kpi({ action:"map", tone:"info", icon:"i-map", label:"Có ranh giới trên bản đồ", value: fmtInt(vung.length), sub:`${diem.length} chỉ có điểm · ${khong.length} chưa có tọa độ`, title:"Mở bản đồ" })}
      ${kpi({ action:"lic:all", tone: hetHan.length ? "overdue is-hot" : (sapHet.length ? "warn" : "none"), icon:"i-calendar-clock", label:"Giấy phép hết hạn, sắp hết", value: hetHan.length + sapHet.length, sub:`${coGP.length} mỏ đã nhập thời hạn giấy phép`, title:"Xem giấy phép và thời hạn" })}
      ${kpi({ action:"review", tone: loiToaDo.length ? "overdue" : "done", icon:"i-alert-octagon", label:"Cảnh báo dữ liệu tọa độ", value: canhBao.length, sub:`${loiToaDo.length} lỗi tọa độ · ${ov.length} cặp chồng lấn`, title:"Mở rà soát dữ liệu" })}
      ${kpi({ action:"chuatt", tone: chuaTT.length ? "none" : "done", icon:"i-clipboard", label:"Chưa cập nhật tình trạng", value: chuaTT.length, sub:`/ ${M.filter(m => m.pl !== "5H").length} mỏ (trừ PL 5H)`, title:"Lọc mỏ chưa cập nhật tình trạng" })}
    </div>

    <div class="grid-2 alert-grid">
      <div class="alert-card">
        <div class="alert-head red"><h3>${icon("i-alert-octagon")}Giấy phép đã hết hạn</h3><span class="alert-count">${hetHan.length}</span></div>
        <div class="alert-list">${hetHan.length ? hetHan.slice(0, 30).map(licRow).join("") : `<div class="empty-note">Không có giấy phép nào đã hết hạn.${!coGP.length ? `<br><span class="muted">Chưa mỏ nào được nhập thời hạn giấy phép.</span>` : ""}</div>`}</div>
      </div>
      <div class="alert-card">
        <div class="alert-head amber"><h3>${icon("i-clock")}Sắp hết hạn (≤ ${HAN_SAP} ngày)</h3><span class="alert-count">${sapHet.length}</span></div>
        <div class="alert-list">${sapHet.length ? sapHet.slice(0, 30).map(licRow).join("") : `<div class="empty-note">Không có giấy phép nào hết hạn trong ${HAN_SAP} ngày tới.</div>`}</div>
      </div>
    </div>

    <div class="grid-2">
      <div class="card">
        <div class="card-row"><div><h3 class="card-title">Theo phụ lục của Biểu</h3><p class="card-sub">Bấm 1 dòng để xem các khu vực mỏ.</p></div>
          <div class="seg" role="group" aria-label="Chỉ tiêu"><button type="button" data-metric="count" class="${ovMetric === "count" ? "on" : ""}">Số mỏ</button><button type="button" data-metric="dt" class="${ovMetric === "dt" ? "on" : ""}">Diện tích</button></div></div>
        ${funnelHtml(DB.phuLuc.map(p => { const l = M.filter(m => m.pl === p.code); return { label: p.code + " — " + p.ten, n: l.length, dt: sumDt(l), go:{ pl: p.code } }; }), "data-go")}
        <div class="status-strip" title="Tình trạng theo dõi quản lý (đã nhập trong chi tiết mỏ)">${ttRows.map(t => `<span style="flex:${ttGroups[t].length}; background:${ttColor(t)};" title="${esc(t)}: ${ttGroups[t].length}"></span>`).join("")}</div>
        <div class="status-legend">${ttRows.slice(0, 6).map(t => `<span><i style="background:${ttColor(t)}"></i>${esc(t)}: <strong>${ttGroups[t].length}</strong></span>`).join("")}</div>
      </div>
      <div class="card">
        <h3 class="card-title">Theo loại khoáng sản</h3><p class="card-sub">Màu trùng với màu ranh giới trên bản đồ.</p>
        ${funnelHtml(topLoai.slice(0, 14).map(k => ({ label: k, n: gl[k].length, dt: sumDt(gl[k]), color: COLORS[k], go:{ loai: k } })), "data-go")}
      </div>
    </div>

    <div class="grid-2">
      <div class="card">
        <h3 class="card-title">15 xã, phường có nhiều mỏ nhất</h3><p class="card-sub">Theo vị trí tọa độ trên địa giới 75 xã, phường (không tính PL 5H).</p>
        ${funnelHtml(topXa.slice(0, 15).map(k => ({ label: k, n: gx[k].length, dt: sumDt(gx[k]), go:{ xa: k } })), "data-go")}
        <div style="margin-top:10px"><button type="button" class="btn small clickable-insight" data-action="xa">Xem đủ 75 xã, phường</button></div>
      </div>
      <div class="card">
        <h3 class="card-title">Điểm cần chú ý</h3><p class="card-sub">Tự động rút ra từ dữ liệu Biểu và thông tin theo dõi.</p>
        <div class="insight-list">${insights.map(i => `<div class="insight-item ${i.level} clickable-insight" ${i.action ? `data-action="${i.action}"` : `data-go='${esc(JSON.stringify(i.go || {}))}'`} role="button" tabindex="0"><span class="dot-icon"></span><span>${i.text}</span></div>`).join("")}</div>
      </div>
    </div>`;
  $$("[data-go]", el).forEach(b => activate(b, () => goList(JSON.parse(b.dataset.go))));
  $$("[data-action]", el).forEach(b => activate(b, () => overviewAction(b.dataset.action)));
  $$("[data-id]", el).forEach(r => activate(r, () => openDetail(r.dataset.id)));
  $$("[data-metric]", el).forEach(b => b.onclick = () => { ovMetric = b.dataset.metric; lsSet("ks_ov_metric", ovMetric); renderOverview(); });
}
function overviewAction(a){
  if(a === "list") return goList({});
  if(a === "quyhoach") return goList({ nh:"pa" });
  if(a === "chuatt") return goList({ tt:"Chưa cập nhật" });
  if(a.startsWith("lic:")){ licTab = a.slice(4) === "all" ? "sap" : a.slice(4); return show("license"); }
  show(a);
}

// ---------------- Danh sách ----------------
let sortKey = "pl", sortDir = 1;
const COLS = [
  ["pl", "Mã", m => m.pl, "", "pl"], ["ten", "Tên mỏ, vị trí", m => m.ten], ["xa", "Xã, phường", m => (m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa).join("; ")],
  ["loai", "Loại khoáng sản", m => m.loai], ["dt", "Diện tích (ha)", dtQL, "num"],
  ["khu", "Ranh giới", m => m.parts.reduce((s, p) => s + p.pts.length, 0), "num"], ["ttql", "Tình trạng", tinhTrang], ["cb", "Cảnh báo", m => m.canhBao.length, "num"]
];
function sortList(list){
  const col = COLS.find(c => c[0] === sortKey) || COLS[0];
  return list.sort((a, b) => {
    let x = col[2](a), y = col[2](b);
    if(sortKey === "pl"){ x = a.pl + "|" + a.sectionCode + "|" + String(a.tt).padStart(4, "0"); y = b.pl + "|" + b.sectionCode + "|" + String(b.tt).padStart(4, "0"); }
    if(x == null || x === "") return 1; if(y == null || y === "") return -1;
    return (typeof x === "number" && typeof y === "number" ? x - y : String(x).localeCompare(String(y), "vi")) * sortDir;
  });
}
// Bố cục tra cứu: thẻ nhóm trên cùng · cây danh mục + bộ lọc đã lưu bên trái · kết quả nhóm theo mục bên phải
let treeBy = lsGet("ks_tree_by", "pl"), treeOpen = lsGet("ks_tree_open", true), treeQ = "", listView = lsGet("ks_list_view", "nhom");
const treeExp = new Set(), grpClosed = new Set();
let savedF = lsGet("ks_saved_filters", []);
const SORTS = [["pl:1", "Mặc định (theo mã)"], ["ten:1", "Tên mỏ A–Z"], ["dt:-1", "Diện tích lớn → nhỏ"], ["dt:1", "Diện tích nhỏ → lớn"], ["xa:1", "Xã, phường A–Z"], ["ttql:1", "Tình trạng"], ["cb:-1", "Nhiều cảnh báo trước"]];
const xaCua = m => (m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa.map(xaChuan).filter(Boolean));
const plTen = c => { const p = DB.phuLuc.find(x => x.code === c); return p ? p.ten : ""; };
const secNgan = s => String(s || "").replace(/^([A-Z]+\.|[IVX]+\.)\s*/, "$1 ").replace(/\s+/g, " ").trim();
// danh sách đã lọc, bỏ qua các khóa của chính cây (để số đếm trên cây phản ánh các bộ lọc khác)
function locTru(keys){ const save = {}; keys.forEach(k => { save[k] = F[k]; F[k] = F0()[k]; }); const r = applyFilter(DB.mines); Object.assign(F, save); return r; }
function treeNodes(){
  const tq = fold(treeQ), hit = t => !tq || fold(t).includes(tq);
  if(treeBy === "pl"){
    const base = locTru(["pl", "sx"]), g = groupBy(base, m => m.pl);
    return DB.phuLuc.filter(p => g[p.code]).map(p => {
      const gs = groupBy(g[p.code], m => m.section || "(không chia mục)");
      const kids = Object.keys(gs).map(s => ({ key: s, label: secNgan(s), n: gs[s].length, on: F.pl === p.code && F.sx === s, f: { pl: p.code, sx: s === "(không chia mục)" ? "" : s } }));
      const label = "PL " + p.code + " — " + p.ten;
      return { key: p.code, label, n: g[p.code].length, on: F.pl === p.code && !F.sx, f: { pl: p.code, sx: "" }, kids: kids.length > 1 ? kids : [], show: hit(label) || kids.some(k => hit(k.label)) };
    }).filter(n => n.show);
  }
  const k = treeBy, base = locTru([k]), g = groupBy(base, k === "xa" ? xaCua : m => m.loai);
  return Object.keys(g).sort((a, b) => g[b].length - g[a].length || a.localeCompare(b, "vi")).filter(hit)
    .map(v => ({ key: v, label: v, n: g[v].length, on: F[k] === v, f: { [k]: v }, dot: k === "loai" ? COLORS[v] : null }));
}
function treeHtml(){
  const nodes = treeNodes(), tot = treeBy === "pl" ? locTru(["pl", "sx"]).length : locTru([treeBy]).length;
  const allOn = treeBy === "pl" ? !F.pl : !F[treeBy];
  const row = (n, lv) => `<div class="tree-row${n.on ? " on" : ""}" style="--lv:${lv}">
      ${n.kids && n.kids.length ? `<button type="button" class="tree-tg" data-tg="${esc(n.key)}" aria-label="Mở/đóng">${icon(treeExp.has(n.key) || (treeQ && n.kids.length) ? "i-chevron-down" : "i-chevron-right", "ic-sm")}</button>` : '<span class="tree-tg"></span>'}
      <button type="button" class="tree-lbl" data-node='${esc(JSON.stringify(n.f))}' title="${esc(n.label)}">${n.dot ? `<span class="dot" style="background:${n.dot}"></span>` : ""}<span class="tree-t">${esc(n.label)}</span></button><span class="tree-n">${n.n}</span></div>`;
  return `<div class="tree-row tree-root${allOn ? " on" : ""}" style="--lv:0"><span class="tree-tg">${icon(treeBy === "pl" ? "i-layers" : treeBy === "xa" ? "i-map-pin" : "i-pickaxe", "ic-sm")}</span>
      <button type="button" class="tree-lbl" data-node='${esc(JSON.stringify(treeBy === "pl" ? { pl: "", sx: "" } : { [treeBy]: "" }))}'><span class="tree-t"><b>${treeBy === "pl" ? "Tất cả phụ lục" : treeBy === "xa" ? "Tất cả xã, phường" : "Tất cả loại khoáng sản"}</b></span></button><span class="tree-n">${tot}</span></div>` +
    (nodes.map(n => row(n, 1) + (n.kids && n.kids.length && (treeExp.has(n.key) || n.on || F.pl === n.key || treeQ) ? n.kids.map(k => row(k, 2)).join("") : "")).join("") || '<div class="empty-note">Không có mục phù hợp.</div>');
}
function renderList(){
  const el = $("#view-list");
  const list = sortList(applyFilter(DB.mines));
  const dem = NHOM.map(n => { const save = [F.nh, F.pl, F.sx]; F.nh = n[0]; F.pl = F.sx = ""; const c = applyFilter(DB.mines).length; [F.nh, F.pl, F.sx] = save; return c; });
  const tongNhom = NHOM.map(n => DB.mines.filter(n[4]).length);
  const curSort = sortKey + ":" + sortDir;
  const groups = [];
  if(listView === "nhom"){
    const keyOf = m => treeBy === "xa" ? (xaCua(m)[0] || "(chưa xác định xã)") : treeBy === "loai" ? m.loai : m.pl + "|" + (m.section || "");
    const idx = {}; list.forEach(m => { const k = keyOf(m); if(!idx[k]){ idx[k] = { k, ms: [] }; groups.push(idx[k]); } idx[k].ms.push(m); });
  } else groups.push({ k: "", ms: list });
  const gTitle = k => { if(treeBy !== "pl") return [k, ""]; const [pl, sec] = k.split("|"); return ["PL " + pl + " — " + plTen(pl), sec ? secNgan(sec) : ""]; };
  let stt = 0;
  const rowHtml = m => { const t = tinhTrang(m), xs = xaCua(m); const np = m.parts.reduce((s, p) => s + p.pts.length, 0); stt++; return `<tr class="clickable" tabindex="0" data-id="${m.id}">
        <td class="num" style="color:var(--text-3)">${stt}</td>
        <td class="nowrap"><span class="badge pl-badge">${esc(maHien(m))}</span></td>
        <td class="name-cell"><div class="proj-name-text">${esc(m.ten)}</div><div class="sub-line">${icon("i-map-pin", "ic-xs")} ${esc(xs.length > 2 ? xs.slice(0, 2).join(", ") + " +" + (xs.length - 2) : xs.join(", ") || "—")}${listView === "bang" && m.secKind && m.secKind !== "Khác" ? " · " + esc(m.secKind) : ""}</div></td>
        <td><span class="dot" style="background:${COLORS[m.loai]}"></span>${esc(m.loai)}</td>
        <td class="num">${fmt(dtQL(m))}</td>
        <td class="num">${m.parts.length ? `<span title="${m.kieu === "vung" ? "Ranh giới vùng" : "Điểm"}, ${np} điểm góc">${m.kieu === "vung" ? "Vùng" : "Điểm"} <span class="muted">${np}</span></span>` : '<span class="due soon">Chưa có</span>'}</td>
        <td><span class="status-pill nowrap ${ttClass(t)}">${esc(t)}</span></td>
        <td class="num">${m.canhBao.length ? `<span class="status-pill ${m.canhBao.some(c => c.loai === "ngoai_tinh" || c.loai === "tu_cat") ? "trehan" : "dang"}" title="${esc(m.canhBao.map(c => c.msg).join("\n"))}">${m.canhBao.length}</span>` : ""}</td></tr>`; };
  const LCOLS = [["pl", "Mã"], ["ten", "Tên mỏ · xã, phường"], ["loai", "Loại khoáng sản"], ["dt", "Diện tích (ha)", "num"], ["khu", "Điểm góc", "num"], ["ttql", "Tình trạng"], ["cb", "Cảnh báo", "num"]];
  const thead = `<thead><tr><th class="num">STT</th>${LCOLS.map(c => `<th class="sortable${c[2] ? " " + c[2] : ""}${c[0] === sortKey ? " sorted" : ""}" data-k="${c[0]}"${c[0] === sortKey && sortDir < 0 ? ' data-dir="desc"' : ""}>${c[1]}</th>`).join("")}</tr></thead>`;
  const body = !list.length ? `<div class="empty-note">Không tìm thấy mỏ phù hợp.<br><button type="button" class="btn small" data-f-reset style="margin-top:8px">Bỏ tất cả bộ lọc</button></div>` :
    listView === "nhom" ? groups.map(g => { const [t1, t2] = gTitle(g.k), closed = grpClosed.has(g.k); return `<section class="res-group${closed ? " closed" : ""}">
        <button type="button" class="res-head" data-grp="${esc(g.k)}" aria-expanded="${!closed}">${icon(closed ? "i-chevron-right" : "i-chevron-down", "ic-sm")}<span class="res-t">${esc(t2 || t1)}</span>
          <span class="muted">(${g.ms.length} khu vực · ${fmt(sumDt(g.ms), 2)} ha)</span>${t2 ? `<span class="res-sub">${esc(t1)}</span>` : ""}</button>
        ${closed ? "" : `<div class="table-scroll"><table class="list-table">${thead}<tbody>${g.ms.map(rowHtml).join("")}</tbody></table></div>`}</section>`; }).join("")
    : `<div class="table-scroll"><table class="list-table">${thead}<tbody>${list.map(rowHtml).join("")}</tbody></table></div>`;
  el.innerHTML = `
    <div class="cat-tabs" role="tablist" aria-label="Nhóm danh mục">${NHOM.map((n, i) => `<button type="button" role="tab" class="cat-tab${F.nh === n[0] ? " on" : ""}" data-nh="${n[0]}" aria-selected="${F.nh === n[0]}">
      ${icon(n[3])}<span><b title="${esc(n[1])}">${n[1]}</b><small>${n[2]}</small></span><em class="cat-n" title="${dem[i]} khu vực khớp bộ lọc / ${tongNhom[i]} khu vực">${dem[i] === tongNhom[i] ? tongNhom[i] : dem[i] + "/" + tongNhom[i]}</em></button>`).join("")}</div>
    <div class="lookup${treeOpen ? "" : " tree-closed"}">
      <aside class="lookup-side">
        <div class="panel lk-tree">
          <div class="lk-head"><h3>Danh mục tra cứu</h3><button type="button" class="tbtn icon-only" id="lk-close" title="Thu gọn danh mục" aria-label="Thu gọn danh mục">«</button></div>
          <div class="seg seg-full" role="group" aria-label="Phân nhóm danh mục">${[["pl", "Phụ lục"], ["loai", "Loại KS"], ["xa", "Xã, phường"]].map(b => `<button type="button" data-tb="${b[0]}" class="${treeBy === b[0] ? "on" : ""}">${b[1]}</button>`).join("")}</div>
          <label class="lk-search">${icon("i-search", "ic-sm")}<input id="lk-q" type="search" placeholder="Tìm trong danh mục..." value="${esc(treeQ)}" aria-label="Tìm trong danh mục"></label>
          <div class="tree" id="lk-tree">${treeHtml()}</div>
        </div>
        <div class="panel lk-saved">
          <div class="lk-head"><h3>Bộ lọc đã lưu</h3></div>
          <div class="saved-list">${savedF.length ? savedF.map((s, i) => `<div class="saved-row"><button type="button" class="tree-lbl" data-sv="${i}" title="Áp dụng bộ lọc">${icon("i-filter", "ic-sm")}<span class="tree-t">${esc(s.ten)}</span></button><button type="button" class="tbtn icon-only" data-sv-del="${i}" title="Xóa bộ lọc đã lưu" aria-label="Xóa bộ lọc ${esc(s.ten)}">${icon("i-x", "ic-sm")}</button></div>`).join("") : '<div class="muted" style="font-size:13px">Chưa có bộ lọc nào.</div>'}</div>
          <form class="saved-add" id="sv-form"><input id="sv-name" placeholder="Tên bộ lọc (vd: Cát sỏi Mường La)" aria-label="Tên bộ lọc"><button class="btn small" type="submit">${icon("i-plus", "ic-sm")} Lưu bộ lọc hiện tại</button></form>
        </div>
      </aside>
      <div class="lookup-main">
        <div class="panel table-panel res-panel">
          <div class="res-top">
            ${treeOpen ? "" : `<button type="button" class="tbtn" id="lk-open" title="Mở danh mục tra cứu">» Danh mục</button>`}
            <h3>Kết quả tra cứu <span class="muted" style="font-weight:400">(${fmtInt(list.length)} khu vực · ${fmt(sumDt(list), 2)} ha)</span></h3>
            <span class="toolbar-spacer"></span>
            <select id="l-sort" aria-label="Sắp xếp">${SORTS.map(o => `<option value="${o[0]}"${o[0] === curSort ? " selected" : ""}>Sắp xếp: ${o[1]}</option>`).join("")}${SORTS.some(o => o[0] === curSort) ? "" : `<option selected>Sắp xếp theo cột</option>`}</select>
            <div class="seg" role="group" aria-label="Kiểu hiển thị"><button type="button" data-lv="nhom" class="${listView === "nhom" ? "on" : ""}" title="Nhóm theo mục">${icon("i-list", "ic-sm")}</button><button type="button" data-lv="bang" class="${listView === "bang" ? "on" : ""}" title="Bảng liền">${icon("i-table", "ic-sm")}</button></div>
          </div>
          <div class="lt-filters res-filters">${filterSelects("pl")}<span class="toolbar-spacer"></span>
            <button class="btn" id="l-map" title="Xem các mỏ đang lọc trên bản đồ">${icon("i-map", "ic-sm")} Bản đồ</button>
            <button class="btn" id="l-kmz" title="Tải ranh giới các mỏ đang lọc dạng KMZ">KMZ</button>
            <button class="btn primary" id="l-xlsx" title="Xuất danh sách đang hiển thị ra Excel">Excel</button></div>
          <div class="chip-row">${chipsHtml()}</div>
          ${listView === "nhom" && groups.length > 1 ? `<div class="res-tools"><button type="button" class="lnk" id="g-all-open">Mở tất cả</button> · <button type="button" class="lnk" id="g-all-close">Thu gọn tất cả</button> <span class="muted">· ${groups.length} nhóm</span></div>` : ""}
          <div class="res-body">${body}</div>
        </div>
      </div>
    </div>`;
  bindFilter(el, renderList);
  const set = patch => { Object.assign(F, patch); saveF(); renderList(); };
  $$("[data-nh]", el).forEach(b => b.onclick = () => { const v = b.dataset.nh; set({ nh: v, pl: F.pl && !NHOM.find(n => n[0] === v)[4]({ pl: F.pl }) ? "" : F.pl, sx: F.pl && !NHOM.find(n => n[0] === v)[4]({ pl: F.pl }) ? "" : F.sx }); });
  $$("[data-tb]", el).forEach(b => b.onclick = () => { treeBy = b.dataset.tb; treeQ = ""; lsSet("ks_tree_by", treeBy); grpClosed.clear(); renderList(); });
  const q = $("#lk-q"); q.oninput = () => { treeQ = q.value; const t = $("#lk-tree"); t.innerHTML = treeHtml(); bindTree(t); };
  function bindTree(t){ $$("[data-node]", t).forEach(b => b.onclick = () => { const f = JSON.parse(b.dataset.node); if(f.pl) treeExp.add(f.pl); set(f); }); $$("[data-tg]", t).forEach(b => b.onclick = () => { const k = b.dataset.tg; treeExp.has(k) ? treeExp.delete(k) : treeExp.add(k); t.innerHTML = treeHtml(); bindTree(t); }); }
  bindTree($("#lk-tree"));
  $("#lk-close").onclick = () => { treeOpen = false; lsSet("ks_tree_open", false); renderList(); };
  if($("#lk-open")) $("#lk-open").onclick = () => { treeOpen = true; lsSet("ks_tree_open", true); renderList(); };
  $$("[data-sv]", el).forEach(b => b.onclick = () => { const s = savedF[+b.dataset.sv]; F = Object.assign(F0(), s.f); $("#global-search").value = F.q; saveF(); renderList(); toast("Đã áp dụng bộ lọc “" + s.ten + "”"); });
  $$("[data-sv-del]", el).forEach(b => b.onclick = () => { const i = +b.dataset.svDel, s = savedF[i]; savedF.splice(i, 1); lsSet("ks_saved_filters", savedF); renderList();
    toast("Đã xóa bộ lọc “" + s.ten + "”", false, { actionLabel: "Hoàn tác", onAction: () => { savedF.splice(i, 0, s); lsSet("ks_saved_filters", savedF); renderList(); } }); });
  $("#sv-form").onsubmit = e => { e.preventDefault(); const ten = $("#sv-name").value.trim();
    if(!Object.keys(F0()).some(k => F[k])) return toast("Chưa có bộ lọc nào đang áp dụng", true);
    if(!ten) { $("#sv-name").focus(); return toast("Nhập tên bộ lọc", true); }
    const f = {}; Object.keys(F0()).forEach(k => { if(F[k]) f[k] = F[k]; });
    savedF = savedF.filter(s => s.ten !== ten).concat([{ ten, f }]); lsSet("ks_saved_filters", savedF); renderList(); toast("Đã lưu bộ lọc “" + ten + "”"); };
  $("#l-sort").onchange = e => { const [k, d] = e.target.value.split(":"); if(!d) return; sortKey = k; sortDir = +d; renderList(); };
  $$("[data-lv]", el).forEach(b => b.onclick = () => { listView = b.dataset.lv; lsSet("ks_list_view", listView); renderList(); });
  $$("[data-grp]", el).forEach(b => b.onclick = () => { const k = b.dataset.grp; grpClosed.has(k) ? grpClosed.delete(k) : grpClosed.add(k); renderList(); });
  if($("#g-all-open")) $("#g-all-open").onclick = () => { grpClosed.clear(); renderList(); };
  if($("#g-all-close")) $("#g-all-close").onclick = () => { groups.forEach(g => grpClosed.add(g.k)); renderList(); };
  $$("th[data-k]", el).forEach(th => th.onclick = () => { if(sortKey === th.dataset.k) sortDir = -sortDir; else { sortKey = th.dataset.k; sortDir = 1; } renderList(); });
  $$("tr[data-id]", el).forEach(r => activate(r, () => openDetail(r.dataset.id)));
  $("#l-kmz").onclick = () => exportKmz(list, "mo-khoang-san-loc");
  $("#l-xlsx").onclick = () => exportExcel(list);
  $("#l-map").onclick = () => show("map");
}

// ---------------- Giấy phép, thời hạn ----------------
let licTab = "sap";
function renderLicense(){
  const el = $("#view-license"), M = DB.mines;
  const coGP = M.filter(m => tdOf(m).thoiHan || tdOf(m).giayPhep);
  const het = coGP.filter(m => hanGiayPhep(m) != null && hanGiayPhep(m) < 0);
  const sap = coGP.filter(m => { const d = hanGiayPhep(m); return d != null && d >= 0 && d <= HAN_SAP; });
  const con = coGP.filter(m => { const d = hanGiayPhep(m); return d != null && d > HAN_SAP; });
  const khongHan = M.filter(m => /cấp phép/i.test(tinhTrang(m)) && !tdOf(m).thoiHan);
  const tabs = [["het", "Đã hết hạn", het, "red"], ["sap", `Sắp hết hạn (≤ ${HAN_SAP} ngày)`, sap, "amber"], ["con", "Còn hạn", con, ""], ["khong", "Đã cấp phép, chưa nhập thời hạn", khongHan, ""]];
  const cur = tabs.find(t => t[0] === licTab) || tabs[1];
  const list = cur[2].slice().sort((a, b) => (hanGiayPhep(a) ?? 1e9) - (hanGiayPhep(b) ?? 1e9));
  el.innerHTML = `
    <div class="kpi-row kpi-row-4">${tabs.map(t => `<div class="kpi-card k-${t[0] === "het" ? (t[2].length ? "overdue" : "done") : t[0] === "sap" ? (t[2].length ? "warn" : "done") : t[0] === "con" ? "done" : "none"} clickable-insight${t[0] === licTab ? " is-sel" : ""}" data-tab="${t[0]}" role="button" tabindex="0">
      <div class="kpi-head"><span class="kpi-badge">${icon(t[0] === "het" ? "i-alert-octagon" : t[0] === "sap" ? "i-clock" : t[0] === "con" ? "i-check-circle" : "i-calendar-clock")}</span><span class="kpi-label">${t[1]}</span></div>
      <div class="kpi-value">${t[2].length}</div><div class="kpi-sub">mỏ</div></div>`).join("")}</div>
    <div class="panel table-panel"><div class="table-scroll"><table class="list-table">
      <thead><tr><th>Mã</th><th>Tên mỏ</th><th>Tổ chức, cá nhân</th><th>Số giấy phép</th><th>Ngày cấp</th><th>Thời hạn</th><th class="num">Còn (ngày)</th><th>Tình trạng</th></tr></thead>
      <tbody>${list.map(m => { const t = tdOf(m), d = hanGiayPhep(m); return `<tr class="clickable" tabindex="0" data-id="${m.id}">
        <td><span class="badge pl-badge">${esc(maHien(m))}</span></td><td class="name-cell">${esc(m.ten)}</td><td>${esc(t.toChuc || "—")}</td><td>${esc(t.giayPhep || "—")}</td>
        <td>${fmtDate(t.ngayCap)}</td><td>${fmtDate(t.thoiHan) || '<span class="muted">chưa nhập</span>'}</td>
        <td class="num">${d == null ? "" : `<span class="due-pill ${d < 0 ? "late" : d <= HAN_SAP ? "soon" : ""}">${d}</span>`}</td>
        <td><span class="status-pill ${ttClass(tinhTrang(m))}">${esc(tinhTrang(m))}</span></td></tr>`; }).join("") ||
      `<tr><td colspan="8"><div class="empty-note">Không có mỏ nào ở nhóm “${esc(cur[1])}”.<br><span class="muted">Nhập giấy phép, thời hạn ở mục “Theo dõi quản lý” trong chi tiết từng mỏ (Danh sách mỏ → bấm vào 1 mỏ).</span></div></td></tr>`}</tbody></table></div></div>`;
  $$("[data-tab]", el).forEach(c => activate(c, () => { licTab = c.dataset.tab; renderLicense(); }));
  $$("tr[data-id]", el).forEach(r => activate(r, () => openDetail(r.dataset.id)));
}

// ---------------- Chi tiết (ngăn kéo bên phải như chi tiết dự án) ----------------
let detailTab = "info";
const CB_TEN = { ngoai_tinh:"Tọa độ ngoài phạm vi tỉnh / lỗi gõ số", tu_cat:"Ranh giới tự cắt (thứ tự điểm đảo)", lech_dien_tich:"Diện tích tính lệch Biểu > 10%",
  thieu_diem:"Chỉ có 2 điểm, chưa khép vùng", thieu_toa_do:"Thiếu / tọa độ không hợp lệ", sai_xa:"Xã ghi trong Biểu khác vị trí tọa độ" };
function closeDetail(){ $("#modal-root").innerHTML = ""; document.body.classList.remove("modal-open"); }
function openDetail(id, tab){
  const m = DB.byId[id]; if(!m) return;
  if(tab) detailTab = tab;
  const td = tdOf(m), dms = lsGet("ks_dms", false), d = hanGiayPhep(m), t = tinhTrang(m);
  const ov = getOverlaps().filter(p => p.includes(m.id)).map(p => DB.byId[p[0] === m.id ? p[1] : p[0]]);
  const np = m.parts.reduce((s, p) => s + p.pts.length, 0);
  const TABS = [["info", "Thông tin"], ["theodoi", "Theo dõi quản lý"], ["toado", `Tọa độ (${np})`], ["canhbao", `Cảnh báo${m.canhBao.length + ov.length ? ` <span class="tab-count">${m.canhBao.length + ov.length}</span>` : ""}`]];
  if(!TABS.some(x => x[0] === detailTab)) detailTab = "info";
  $("#modal-root").innerHTML = `
    <div class="overlay drawer-overlay" id="overlay">
      <div class="modal drawer" role="dialog" aria-label="Chi tiết mỏ" tabindex="-1">
        <div class="modal-head">
          <div><h2>${esc(m.ten)}</h2>
            <div class="meta">Phụ lục ${esc(m.pl)}${m.section ? " · " + esc(m.section) : ""} · TT ${esc(String(m.tt))} · ${esc(m.loai)} · ${esc((m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa).join(", ") || "chưa xác định xã")}</div></div>
          <button class="close-x" id="d-close" aria-label="Đóng">&times;</button>
        </div>
        <div class="drawer-summary">
          <span class="status-pill ${ttClass(t)}">${esc(t)}</span>
          <span class="sum-item">Diện tích: <strong>${dtQL(m) ? fmt(dtQL(m), 2) + " ha" : "—"}</strong></span>
          <span class="sum-item">Ranh giới: <strong>${m.parts.length ? (m.kieu === "vung" ? m.parts.length + " vùng" : "điểm") + " · " + np + " điểm góc" : "chưa có tọa độ"}</strong></span>
          ${td.thoiHan ? `<span class="sum-item">Giấy phép đến: <strong>${fmtDate(td.thoiHan)}</strong> <span class="due ${d < 0 ? "late" : d <= HAN_SAP ? "soon" : ""}">(${d < 0 ? "quá " + (-d) : "còn " + d} ngày)</span></span>` : ""}
          ${m.canhBao.length ? `<span class="sum-item due late">${m.canhBao.length} cảnh báo dữ liệu</span>` : ""}
        </div>
        <div class="drawer-tabs" role="tablist">${TABS.map(([k, l]) => `<button type="button" role="tab" data-tab="${k}" class="${k === detailTab ? "active" : ""}">${l}</button>`).join("")}</div>
        <div class="modal-body">
          <section class="drawer-pane" data-pane="info">
            <dl class="kv">
              <dt>Tên mỏ, vị trí</dt><dd>${esc(m.ten)}</dd>
              <dt>Loại khoáng sản</dt><dd><span class="dot" style="background:${COLORS[m.loai]}"></span>${esc(m.loai)}</dd>
              <dt>Nhóm quy hoạch</dt><dd>${esc(m.secKind)}${m.section ? ` <span class="muted">(${esc(m.section)})</span>` : ""}</dd>
              <dt>Xã, phường (theo Biểu)</dt><dd>${esc(m.xaText || m.xa.join("; ")) || "—"}</dd>
              <dt>Xã, phường (theo tọa độ)</dt><dd>${esc((m.xaBanDo || []).join("; ")) || "—"}</dd>
              <dt>Diện tích theo Biểu</dt><dd>${m.dienTichBieu != null ? fmt(m.dienTichBieu, 3) + " ha" : "—"}${m.dienTichPhuTro != null ? " (phụ trợ " + fmt(m.dienTichPhuTro, 2) + " ha)" : ""}</dd>
              <dt>Diện tích tính từ tọa độ</dt><dd>${m.dienTichTinh != null ? fmt(m.dienTichTinh, 2) + " ha" + (m.lechDienTich != null ? ` <span class="muted">(lệch ${m.lechDienTich > 0 ? "+" : ""}${String(m.lechDienTich).replace(".", ",")}%)</span>` : "") : "—"}</dd>
              ${m.tinhTrangBieu ? `<dt>Tình trạng (Biểu)</dt><dd>${esc(m.tinhTrangBieu)}</dd>` : ""}
              ${m.mucTieu ? `<dt>Mục tiêu</dt><dd>${esc(m.mucTieu)}</dd>` : ""}
              ${m.ghiChu ? `<dt>Ghi chú (Biểu)</dt><dd>${esc(m.ghiChu)}</dd>` : ""}
              <dt>Nguồn</dt><dd class="muted">${esc(RAW.nguon || "")} — sheet “${esc(m.sheet)}”, dòng ${m.row}</dd>
            </dl>
          </section>
          <section class="drawer-pane" data-pane="theodoi">
            <div class="field-grid" id="d-form">
              <div><label>Tình trạng quản lý</label><select name="tinhTrang"><option value="">— Chưa cập nhật —</option>${TINH_TRANG.map(x => `<option${td.tinhTrang === x ? " selected" : ""}>${x}</option>`).join("")}</select></div>
              <div><label>Tổ chức, cá nhân</label><input type="text" name="toChuc" value="${esc(td.toChuc)}"></div>
              <div><label>Số giấy phép / quyết định</label><input type="text" name="giayPhep" value="${esc(td.giayPhep)}"></div>
              <div><label>Công suất / trữ lượng</label><input type="text" name="congSuat" value="${esc(td.congSuat)}"></div>
              <div><label>Ngày cấp</label><input type="date" name="ngayCap" value="${esc(td.ngayCap)}"></div>
              <div><label>Thời hạn đến</label><input type="date" name="thoiHan" value="${esc(td.thoiHan)}"></div>
              <div style="grid-column:1/-1"><label>Ghi chú theo dõi</label><textarea name="ghiChu" rows="3">${esc(td.ghiChu)}</textarea></div>
            </div>
            ${td.capNhat ? `<p class="muted" style="font-size:12px">Cập nhật lần cuối ${esc(td.capNhat)} — lưu trên trình duyệt này; sao lưu ở mục Dữ liệu, sao lưu.</p>` : `<p class="muted" style="font-size:12px">Thông tin lưu trên trình duyệt này; sao lưu định kỳ ở mục Dữ liệu, sao lưu.</p>`}
          </section>
          <section class="drawer-pane" data-pane="toado">
            <div class="toolbar" style="margin-bottom:8px"><span class="muted" style="font-size:12.5px">VN-2000, KTT 104°00', múi chiếu 3°; WGS84 tính theo 7 tham số.</span><span class="toolbar-spacer"></span>
              <label class="chk-inline"><input type="checkbox" id="d-dms"${dms ? " checked" : ""}> Độ-phút-giây</label>
              <button class="btn small" id="d-copy" ${m.parts.length ? "" : "disabled"}>Sao chép bảng</button></div>
            ${m.parts.map(p => `<h4 class="pane-sub">${esc(p.label || "Ranh giới")} <span class="muted">— ${p.pts.length} điểm${p.dienTich != null ? " · Biểu " + fmt(p.dienTich, 3) + " ha" : ""}${p.dienTichTinh != null ? " · tính " + fmt(p.dienTichTinh, 2) + " ha" : ""}</span></h4>
              <table class="coord-table"><thead><tr><th>Điểm</th><th class="num">X (m)</th><th class="num">Y (m)</th><th class="num">Vĩ độ</th><th class="num">Kinh độ</th></tr></thead><tbody>
              ${p.pts.map(pt => `<tr><td>${esc(pt.ten)}</td><td class="num">${fmt(pt.x, 3)}</td><td class="num">${fmt(pt.y, 3)}</td><td class="num">${dms ? K.toDms(pt.lat) : pt.lat.toFixed(7)}</td><td class="num">${dms ? K.toDms(pt.lon) : pt.lon.toFixed(7)}</td></tr>`).join("")}</tbody></table>`).join("") || '<div class="empty-note">Biểu chưa có tọa độ cho khu vực này.</div>'}
          </section>
          <section class="drawer-pane" data-pane="canhbao">
            ${m.canhBao.map(c => `<div class="inline-warn ${c.loai === "ngoai_tinh" || c.loai === "tu_cat" ? "danger" : ""}"><strong>${esc(CB_TEN[c.loai] || c.loai)}:</strong> ${esc(c.msg)}</div>`).join("")}
            ${ov.length ? `<div class="inline-warn">Ranh giới chồng lấn với: ${ov.map(o => `<a href="#" class="lnk" data-open="${o.id}">${esc(maHien(o) + " " + o.ten)}</a>`).join("; ")}</div>` : ""}
            ${!m.canhBao.length && !ov.length ? '<div class="empty-note">Không phát hiện vấn đề với dữ liệu tọa độ của khu vực này.</div>' : ""}
          </section>
        </div>
        <div class="modal-foot">
          <button class="btn" id="d-map" ${m.parts.length ? "" : "disabled"}>${icon("i-map", "ic-sm")} Xem trên bản đồ</button>
          <button class="btn" id="d-kmz" ${m.parts.length ? "" : "disabled"}>Tải KMZ</button>
          <span style="flex:1"></span>
          <button class="btn primary" id="d-save">Lưu theo dõi</button>
        </div>
      </div>
    </div>`;
  document.body.classList.add("modal-open");
  const root = $("#modal-root");
  const setTab = k => { detailTab = k; $$(".drawer-tabs button", root).forEach(b => b.classList.toggle("active", b.dataset.tab === k)); $$(".drawer-pane", root).forEach(p => p.classList.toggle("active", p.dataset.pane === k)); };
  setTab(detailTab);
  $$(".drawer-tabs button", root).forEach(b => b.onclick = () => setTab(b.dataset.tab));
  const ovl = $("#overlay"); let down = false;
  ovl.addEventListener("mousedown", e => down = e.target === ovl); ovl.addEventListener("click", e => { if(e.target === ovl && down) closeDetail(); });
  $("#d-close").onclick = closeDetail;
  $$("[data-open]", root).forEach(a => a.onclick = e => { e.preventDefault(); openDetail(a.dataset.open, "info"); });
  $("#d-dms").onchange = e => { lsSet("ks_dms", e.target.checked); openDetail(id); };
  $("#d-map").onclick = () => { closeDetail(); focusId = m.id; show("map"); };
  $("#d-kmz").onclick = () => exportKmz([m], m.pl + "-" + m.tt + "-" + slug(m.ten));
  $("#d-copy").onclick = () => {
    const tsv = ["Khu\tĐiểm\tX\tY\tVĩ độ\tKinh độ"].concat(m.parts.flatMap(p => p.pts.map(pt => [p.label, pt.ten, pt.x, pt.y, pt.lat, pt.lon].join("\t")))).join("\n");
    navigator.clipboard.writeText(tsv).then(() => toast("Đã sao chép tọa độ — dán vào Excel"), () => toast("Trình duyệt chặn sao chép", true));
  };
  $("#d-save").onclick = () => {
    const v = {}; $$("#d-form [name]").forEach(i => { if(i.value.trim()) v[i.name] = i.value.trim(); });
    if(v.ngayCap && v.thoiHan && v.thoiHan < v.ngayCap){ setTab("theodoi"); toast("Thời hạn đến phải sau ngày cấp", true); return; }
    v.capNhat = new Date().toLocaleString("vi-VN");
    v.ten = m.ten; v.pl = m.pl; if(m.tam) v.tam = [+m.tam[0].toFixed(6), +m.tam[1].toFixed(6)]; // để nhận lại đúng mỏ khi Biểu đánh số lại
    TD[m.id] = v; lsSet(LS_TD, TD); toast("Đã lưu theo dõi mỏ"); updateLicenseCount(); openDetail(id); if(current !== "map") render();
  };
  $(".modal.drawer", root).focus();
}

// ---------------- Bản đồ ----------------
let MAP = null, mineLayer = null, xaLayer = null, vxLayer = null, focusId = null, layerById = {};
const hiddenLoai = new Set(), hiddenTT = new Set();
let legendOpen = lsGet("ks_legend_open", false);
let mapMode = lsGet("ks_map_mode", "loai"); // tô màu ranh giới: "loai" (loại khoáng sản) | "tt" (tình trạng cấp phép)
const TT_COLORS = { "Chưa cập nhật": "#9aa3ad", "Chưa cấp phép": "#64748b", "Đang lập hồ sơ đấu giá": "#f2b632", "Đã đấu giá quyền khai thác": "#f97316",
  "Đã cấp phép thăm dò": "#38bdf8", "Đã cấp phép khai thác": "#16a34a", "Tạm dừng khai thác": "#a855f7", "Đã đóng cửa mỏ": "#7c2d12",
  "Khoanh định bảo vệ": "#0e7490", "Đưa ra khỏi quy hoạch": "#dc2626" };
const mapKey = m => mapMode === "tt" ? tinhTrang(m) : m.loai;
const mapHidden = () => mapMode === "tt" ? hiddenTT : hiddenLoai;
function mapColor(m){ if(mapMode !== "tt") return COLORS[m.loai]; const t = tinhTrang(m); return TT_COLORS[t] || K.colorFor("tt:" + t, TT_COLORS); }
function renderMap(){
  const el = $("#view-map");
  if(!window.L){
    el.innerHTML = '<div class="panel"><div class="empty-note"><span class="spinner"></span>Đang tải bản đồ...</div></div>';
    loadLib("L").then(() => current === "map" && renderMap()).catch(e => el.innerHTML = `<div class="panel"><div class="empty-note" style="color:var(--red)">${esc(e.message)}</div><div style="text-align:center"><button class="btn" onclick="renderMap()">Thử lại</button></div></div>`);
    return;
  }
  if(!MAP){
    el.innerHTML = `<div class="panel map-panel">
      <div class="toolbar map-toolbar" id="map-toolbar"></div>
      <div class="chip-row" id="map-chips"></div>
      <div class="map-legend" id="map-legend"></div>
      <div class="map-tool-panel" id="map-tool-panel" hidden></div>
      <div class="map-wrap"><div id="map-canvas"></div>
      <div class="map-tools map-float" role="group" aria-label="Tiện ích bản đồ">
        <button type="button" class="btn" data-tool="find">${icon("i-crosshair", "ic-sm")} Tìm theo tọa độ</button>
        <button type="button" class="btn" data-tool="dist">${icon("i-ruler", "ic-sm")} Đo khoảng cách</button>
        <button type="button" class="btn" data-tool="area">${icon("i-hexagon", "ic-sm")} Đo diện tích</button></div>
      </div>
      <div id="map-note" class="muted" style="font-size:12px; margin-top:8px"></div></div>`;
    MAP = L.map("map-canvas").setView([21.2, 104.0], 9);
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
    wireMapTools();
  } else setTimeout(() => MAP.invalidateSize(), 50);
  drawMines();
}
function drawMines(){
  const loiGo = m => m.canhBao.some(c => c.loai === "ngoai_tinh" && /kiểm tra lỗi gõ/.test(c.msg));
  const all = applyFilter(DB.mines);
  const hid = mapHidden();
  const list = all.filter(m => m.parts.length && !hid.has(mapKey(m)) && !loiGo(m));
  const bad = all.filter(loiGo);
  const coTd = all.filter(m => m.parts.length && !loiGo(m)), demKey = {};
  coTd.forEach(m => { const k = mapKey(m); demKey[k] = (demKey[k] || 0) + 1; });
  const loais = mapMode === "tt" ? TINH_TRANG.concat(["Chưa cập nhật"]).filter(k => demKey[k]).concat(uniq(Object.keys(demKey)).filter(k => !TT_COLORS[k]))
    : uniq(coTd.map(m => m.loai));
  const keyColor = k => mapMode === "tt" ? (TT_COLORS[k] || K.colorFor("tt:" + k, TT_COLORS)) : COLORS[k];
  $("#map-toolbar").innerHTML = `<div class="lt-filters">${filterSelects()}</div><span class="toolbar-spacer"></span>
    <button class="btn" id="m-fit">Thu phóng vừa</button><button class="btn primary" id="m-kmz">Tải KMZ đang hiển thị</button>`;
  $("#map-chips").innerHTML = chipsHtml();
  $("#map-legend").innerHTML = `<div class="seg" role="group" aria-label="Tô màu ranh giới theo"><button type="button" data-mode="loai" class="${mapMode === "loai" ? "on" : ""}">Loại khoáng sản</button><button type="button" data-mode="tt" class="${mapMode === "tt" ? "on" : ""}">Tình trạng cấp phép</button></div>
    <button type="button" class="btn small" id="m-leg" aria-expanded="${legendOpen}">${icon(legendOpen ? "i-chevron-down" : "i-chevron-right", "ic-sm")} Chú giải (${loais.length}${hid.size ? ", ẩn " + loais.filter(l => hid.has(l)).length : ""})</button>
    ${legendOpen ? '<span class="muted">Bấm để ẩn/hiện:</span>' : ""}` + (legendOpen ? "" : loais.filter(l => hid.has(l)).length ? `<button type="button" class="lnk btn-lnk" id="m-showall">Hiện tất cả</button>` : "") + (!legendOpen ? "" : loais.map(l => `<label class="legend-item${hid.has(l) ? " off" : ""}"><input type="checkbox" data-loai="${esc(l)}"${hid.has(l) ? "" : " checked"}><span class="dot" style="background:${keyColor(l)}"></span>${esc(l)} <span class="muted">${demKey[l]}</span></label>`).join(""));
  $("#map-note").innerHTML = `Hiển thị <strong>${fmtInt(list.length)}</strong> khu vực có tọa độ khớp bộ lọc. Phóng to từ mức 15 để hiện số hiệu điểm góc.` +
    (bad.length ? ` <span class="due late">${bad.length} khu vực có điểm tọa độ sai (ngoài tỉnh) không vẽ: ${bad.map(m => `<a href="#" class="lnk" data-open="${m.id}">${esc(maHien(m))}</a>`).join(", ")}</span>` : "");
  const pnl = $("#view-map");
  bindFilter(pnl, drawMines);
  $$("[data-loai]", pnl).forEach(c => c.onchange = () => { c.checked ? hid.delete(c.dataset.loai) : hid.add(c.dataset.loai); drawMines(); });
  $("#m-leg").onclick = () => { legendOpen = !legendOpen; lsSet("ks_legend_open", legendOpen); drawMines(); };
  if($("#m-showall")) $("#m-showall").onclick = () => { hid.clear(); drawMines(); };
  $$("[data-mode]", pnl).forEach(b => b.onclick = () => { mapMode = b.dataset.mode; lsSet("ks_map_mode", mapMode); drawMines(); });
  $$("[data-open]", pnl).forEach(a => a.onclick = e => { e.preventDefault(); openDetail(a.dataset.open, "canhbao"); });
  if(mineLayer) MAP.removeLayer(mineLayer);
  mineLayer = L.featureGroup(); layerById = {};
  list.forEach(m => {
    const color = mapColor(m), g = L.featureGroup();
    m.parts.forEach(p => {
      if(p.kieu === "vung") L.polygon(p.pts.map(q => [q.lat, q.lon]), { color, weight: 2, fillOpacity: 0.3 }).addTo(g);
      else p.pts.forEach(q => L.circleMarker([q.lat, q.lon], { radius: 6, color: "#fff", weight: 1.5, fillColor: color, fillOpacity: 1 }).addTo(g));
    });
    g.bindTooltip(esc(maHien(m) + " " + m.ten), { sticky: true });
    g.bindPopup(() => `<div class="map-pop"><b>${esc(m.ten)}</b><div class="muted">${esc(m.loai)} · ${esc((m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa).join("; "))}</div>
      <div>Phụ lục ${m.pl} — ${esc(m.secKind)}</div>${dtQL(m) ? `<div>Diện tích: ${fmt(dtQL(m))} ha</div>` : ""}<div>Tình trạng: ${esc(tinhTrang(m))}</div>
      <div style="margin-top:6px"><button class="btn small primary" onclick="openDetail('${m.id}')">Chi tiết</button> <button class="btn small" onclick="exportKmz([DB.byId['${m.id}']],'${m.pl}-${m.tt}')">KMZ</button></div></div>`);
    g.off("click", g._openPopup, g); g.on("click", e => { if(!toolMode) g.openPopup(e.latlng); }); // đang đo/tìm điểm: bấm vào mỏ không mở cửa sổ, để điểm bấm rơi xuống bản đồ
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

// ---------------- Tiện ích bản đồ: tìm điểm theo tọa độ, đo khoảng cách, đo diện tích ----------------
let toolMode = null, mtLayer = null, measurePts = [], findPt = null;
const KTT_LIST = () => Array.from(new Set(Object.values(K.KTT).concat([104]))).sort((a, b) => a - b);
const vnOf = (lat, lon) => K.wgs84ToVn2000(lat, lon); // [X Bắc, Y Đông] KTT 104°, múi 3° — cùng hệ với tọa độ trong Biểu
const fmtM = m => m >= 1000 ? fmt(m / 1000, 3) + " km" : fmt(m, 1) + " m";
const fmtA = a => fmt(a, 0) + " m² (" + fmt(a / 10000, 4) + " ha)";
function segDist(p, a, b){ // khoảng cách điểm p tới đoạn ab, mặt phẳng {x,y}
  const dx = b.x - a.x, dy = b.y - a.y, l2 = dx * dx + dy * dy;
  let t = l2 ? ((p.x - a.x) * dx + (p.y - a.y) * dy) / l2 : 0; t = Math.max(0, Math.min(1, t));
  return Math.hypot(p.x - a.x - t * dx, p.y - a.y - t * dy);
}
/** Điểm (lat, lon) thuộc xã nào, nằm trong khu vực mỏ nào, gần mỏ nào. */
function traDiem(lat, lon){
  const v = vnOf(lat, lon), p = { x: v[0], y: v[1] };
  const trong = [], gan = [];
  DB.mines.forEach(m => {
    if(!m.parts.length || m.canhBao.some(c => c.loai === "ngoai_tinh")) return;
    let inside = false, d = Infinity;
    m.parts.forEach(pt => {
      if(pt.kieu === "vung" && pt.pts.length > 2){
        if(ringContains(pt.pts.map(q => [q.lon, q.lat]), lon, lat)) inside = true;
        pt.pts.forEach((q, i) => { d = Math.min(d, segDist(p, q, pt.pts[(i + 1) % pt.pts.length])); });
      } else pt.pts.forEach(q => { d = Math.min(d, Math.hypot(p.x - q.x, p.y - q.y)); });
    });
    if(inside) trong.push(m); else if(isFinite(d)) gan.push({ m, d });
  });
  gan.sort((a, b) => a.d - b.d);
  return { lat, lon, x: v[0], y: v[1], xa: xaAt(lat, lon), trong, gan: gan.slice(0, 3) };
}
function toolPanel(){
  const el = $("#map-tool-panel"); if(!el) return;
  $$("[data-tool]").forEach(b => b.classList.toggle("on", b.dataset.tool === toolMode));
  $("#map-canvas").classList.toggle("tool-on", !!toolMode);
  if(!toolMode){ el.hidden = true; el.innerHTML = ""; return; }
  el.hidden = false;
  if(toolMode === "find"){
    const he = $("#tf-he") ? $("#tf-he").value : "vn", ktt0 = $("#tf-ktt") ? $("#tf-ktt").value : "104", a0 = $("#tf-a") ? $("#tf-a").value : "", b0 = $("#tf-b") ? $("#tf-b").value : "";
    el.innerHTML = `<form id="tf-form" class="tool-form">
        <label>Hệ tọa độ <select id="tf-he"><option value="vn"${he === "vn" ? " selected" : ""}>VN-2000 (X, Y — mét)</option><option value="wgs"${he === "wgs" ? " selected" : ""}>WGS84 (vĩ độ, kinh độ)</option></select></label>
        <label${he === "wgs" ? " hidden" : ""}>Kinh tuyến trục <select id="tf-ktt">${KTT_LIST().map(k => `<option value="${k}"${String(k) === ktt0 ? " selected" : ""}>${String(k).replace(".", ",")}°</option>`).join("")}</select></label>
        <label>${he === "vn" ? "X (Bắc)" : "Vĩ độ"} <input id="tf-a" inputmode="decimal" value="${esc(a0)}" placeholder="${he === "vn" ? "2356109" : "21,2995"}"></label>
        <label>${he === "vn" ? "Y (Đông)" : "Kinh độ"} <input id="tf-b" inputmode="decimal" value="${esc(b0)}" placeholder="${he === "vn" ? "500306" : "104,0048"}"></label>
        <button class="btn primary" type="submit">${icon("i-search", "ic-sm")} Tìm</button>
        <span class="muted">hoặc bấm vào một điểm trên bản đồ</span></form><div id="tf-res"></div>`;
    $("#tf-he").onchange = toolPanel;
    $("#tf-form").onsubmit = e => {
      e.preventDefault();
      const a = K.parseNum($("#tf-a").value), b = K.parseNum($("#tf-b").value);
      if(!isFinite(a) || !isFinite(b) || a == null || b == null) return toast("Nhập đủ hai giá trị tọa độ", true);
      let ll;
      if($("#tf-he").value === "vn"){
        if(a < 1e6 || b < 1e5) return toast("Tọa độ VN-2000 cần X khoảng 2.2xx.xxx và Y khoảng 3xx.xxx–6xx.xxx (mét)", true);
        ll = K.vn2000ToWgs84(a, b, { lon0: Number($("#tf-ktt").value) });
      } else {
        if(Math.abs(a) > 90 || Math.abs(b) > 180) return toast("Vĩ độ, kinh độ không hợp lệ", true);
        ll = [a, b];
      }
      datDiem(ll[0], ll[1], true);
    };
    if(findPt) ketQuaDiem();
  } else {
    const n = measurePts.length, xy = measurePts.map(q => { const v = vnOf(q[0], q[1]); return { x: v[0], y: v[1] }; });
    let dai = 0; for(let i = 1; i < n; i++) dai += Math.hypot(xy[i].x - xy[i - 1].x, xy[i].y - xy[i - 1].y);
    const dong = n > 2 ? Math.hypot(xy[0].x - xy[n - 1].x, xy[0].y - xy[n - 1].y) : 0;
    el.innerHTML = `<div class="tool-form"><strong>${toolMode === "dist" ? "Đo khoảng cách" : "Đo diện tích"}</strong>
      <span class="muted">Bấm lần lượt các điểm trên bản đồ (${n} điểm).</span>
      ${toolMode === "dist" ? `<span class="tool-val" id="tm-val">Tổng chiều dài: <b>${fmtM(dai)}</b></span>`
        : `<span class="tool-val" id="tm-val">${n > 2 ? `Diện tích: <b>${fmtA(K.ringArea(xy))}</b> · Chu vi: <b>${fmtM(dai + dong)}</b>` : "Cần ít nhất 3 điểm"}</span>`}
      <span class="toolbar-spacer"></span>
      <button class="btn small" id="tm-undo"${n ? "" : " disabled"}>${icon("i-undo", "ic-sm")} Bỏ điểm cuối</button>
      <button class="btn small" id="tm-clear"${n ? "" : " disabled"}>${icon("i-trash", "ic-sm")} Đo lại</button></div>
      <div class="muted tool-note">Tính trên mặt phẳng VN-2000 (KTT 104°, múi 3°) — cùng cách tính diện tích từ tọa độ điểm góc của Biểu.</div>`;
    $("#tm-undo").onclick = () => { measurePts.pop(); veDo(); };
    $("#tm-clear").onclick = () => { measurePts = []; veDo(); };
  }
}
function ketQuaDiem(){
  const r = findPt, box = $("#tf-res"); if(!r) return;
  const ktt = $("#tf-ktt") ? Number($("#tf-ktt").value) : 104, vk = K.wgs84ToVn2000(r.lat, r.lon, { lon0: ktt });
  const moLnk = m => `<a href="#" class="lnk" data-open="${m.id}">${esc(maHien(m))}</a> ${esc(m.ten)}`;
  const html = `<div class="tool-res">
    <div><span class="muted">WGS84:</span> ${fmt(r.lat, 6)}, ${fmt(r.lon, 6)} <span class="muted">(${K.toDms(r.lat)} N, ${K.toDms(r.lon)} E)</span></div>
    <div><span class="muted">VN-2000 KTT ${String(ktt).replace(".", ",")}°:</span> X = ${fmt(vk[0], 2)}; Y = ${fmt(vk[1], 2)}</div>
    <div><span class="muted">Xã, phường:</span> <b>${r.xa ? esc(r.xa) : "Ngoài địa giới 75 xã, phường của tỉnh"}</b></div>
    <div><span class="muted">Nằm trong khu vực mỏ:</span> ${r.trong.length ? r.trong.map(moLnk).join("; ") : "<b>Không</b>"}</div>
    ${r.gan.length ? `<div><span class="muted">Khu vực gần nhất:</span> ${r.gan.map(g => moLnk(g.m) + ` <span class="muted">— cách ${fmtM(g.d)}</span>`).join("; ")}</div>` : ""}</div>`;
  if(box){ box.innerHTML = html; $$("[data-open]", box).forEach(a => a.onclick = e => { e.preventDefault(); openDetail(a.dataset.open); }); }
}
function datDiem(lat, lon, bay){
  findPt = traDiem(lat, lon);
  mtLayer.clearLayers();
  L.circleMarker([lat, lon], { radius: 9, color: "#fff", weight: 3, fillColor: "#e11d48", fillOpacity: 1 }).addTo(mtLayer)
    .bindTooltip(findPt.xa || "Ngoài tỉnh", { permanent: true, direction: "top", offset: [0, -10], className: "vx" });
  if(bay) MAP.setView([lat, lon], Math.max(MAP.getZoom(), 15));
  ketQuaDiem();
}
function veDo(){
  mtLayer.clearLayers();
  const ll = measurePts;
  if(ll.length > 1 || (toolMode === "area" && ll.length > 2)){
    (toolMode === "area" && ll.length > 2 ? L.polygon(ll, { color: "#f2b632", weight: 3, fillOpacity: 0.2, interactive: false })
      : L.polyline(ll, { color: "#f2b632", weight: 3, dashArray: "6 4", interactive: false })).addTo(mtLayer);
  }
  ll.forEach(q => L.circleMarker(q, { radius: 5, color: "#111", weight: 2, fillColor: "#f2b632", fillOpacity: 1, interactive: false }).addTo(mtLayer));
  toolPanel();
}
function setTool(t){
  toolMode = toolMode === t ? null : t;
  measurePts = []; findPt = null; if(mtLayer) mtLayer.clearLayers();
  if(MAP){ toolMode && toolMode !== "find" ? MAP.doubleClickZoom.disable() : MAP.doubleClickZoom.enable(); MAP.closePopup(); }
  toolPanel();
}
function wireMapTools(){
  mtLayer = L.layerGroup().addTo(MAP);
  $$("[data-tool]").forEach(b => b.onclick = () => setTool(b.dataset.tool));
  MAP.on("click", e => {
    if(!toolMode) return;
    if(toolMode === "find") datDiem(e.latlng.lat, e.latlng.lng, false);
    else { measurePts.push([e.latlng.lat, e.latlng.lng]); veDo(); }
  });
}

// ---------------- Theo xã, phường ----------------
let xaSort = "n";
function renderXa(){
  const el = $("#view-xa");
  const M = DB.mines.filter(m => m.pl !== "5H");
  const g = groupBy(M, m => (m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa.map(xaChuan).filter(Boolean)));
  const rows = XA_LIST.map(x => { const l = g[x.ten] || []; const gl = groupBy(l, m => m.loai); const loai = Object.keys(gl).sort((a, b) => gl[b].length - gl[a].length);
    return { ten: x.ten, n: l.length, dt: sumDt(l), loai, gl, gp: l.filter(m => /cấp phép/i.test(tinhTrang(m))).length, cb: l.filter(m => m.canhBao.length).length }; });
  rows.sort((a, b) => xaSort === "ten" ? a.ten.localeCompare(b.ten, "vi") : xaSort === "dt" ? b.dt - a.dt : b.n - a.n);
  const coMo = rows.filter(r => r.n).length, max = Math.max(1, ...rows.map(r => r.n));
  el.innerHTML = `
    <div class="toolbar"><span class="muted">${coMo}/${rows.length} xã, phường có khu vực mỏ, điểm khoáng sản (không tính PL 5H). Mỏ nằm trên nhiều xã được tính ở mỗi xã.</span>
      <span class="toolbar-spacer"></span>
      <div class="seg" role="group" aria-label="Sắp xếp"><button type="button" data-s="n" class="${xaSort === "n" ? "on" : ""}">Nhiều mỏ</button><button type="button" data-s="dt" class="${xaSort === "dt" ? "on" : ""}">Diện tích</button><button type="button" data-s="ten" class="${xaSort === "ten" ? "on" : ""}">Tên A–Z</button></div>
      <button class="btn" id="xa-xlsx">Xuất Excel</button></div>
    <div class="panel table-panel"><div class="table-scroll"><table class="list-table">
      <thead><tr><th class="num">#</th><th>Xã, phường</th><th class="num">Số mỏ</th><th style="width:22%"></th><th class="num">Diện tích (ha)</th><th>Loại khoáng sản</th><th class="num">Đã cấp phép</th><th class="num">Cảnh báo</th></tr></thead>
      <tbody>${rows.map((r, i) => `<tr class="clickable${r.n ? "" : " row-dim"}" tabindex="0" data-xa="${esc(r.ten)}">
        <td class="num" style="color:var(--text-3)">${i + 1}</td><td class="name-cell">${esc(r.ten)}</td><td class="num"><strong>${r.n || ""}</strong></td>
        <td><div class="progress-bar"><div style="width:${r.n / max * 100}%"></div></div></td>
        <td class="num">${r.n ? fmt(r.dt, 2) : ""}</td>
        <td>${r.loai.slice(0, 3).map(l => `<span class="loai-tag"><span class="dot" style="background:${COLORS[l]}"></span>${esc(l)} ${r.gl[l].length}</span>`).join("")}${r.loai.length > 3 ? `<span class="muted"> +${r.loai.length - 3}</span>` : ""}</td>
        <td class="num">${r.gp || ""}</td><td class="num">${r.cb ? `<span class="status-pill dang">${r.cb}</span>` : ""}</td></tr>`).join("")}</tbody></table></div></div>`;
  $$("[data-s]", el).forEach(b => b.onclick = () => { xaSort = b.dataset.s; renderXa(); });
  $$("tr[data-xa]", el).forEach(r => activate(r, () => goList({ xa: r.dataset.xa })));
  $("#xa-xlsx").onclick = () => withXlsx(() => {
    const a = [["STT", "Xã, phường", "Số mỏ", "Diện tích (ha)", "Loại khoáng sản", "Đã cấp phép", "Có cảnh báo"]];
    rows.forEach((r, i) => a.push([i + 1, r.ten, r.n, r.n ? Math.round(r.dt * 100) / 100 : "", r.loai.map(l => l + " (" + r.gl[l].length + ")").join("; "), r.gp, r.cb]));
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a), "Theo xa"); XLSX.writeFile(wb, "mo-khoang-san-theo-xa-" + today() + ".xlsx");
  });
}

// ---------------- Rà soát dữ liệu ----------------
function renderReview(){
  const el = $("#view-review");
  const groups = {};
  DB.mines.forEach(m => m.canhBao.forEach(c => (groups[c.loai] = groups[c.loai] || []).push({ m, c })));
  const ov = getOverlaps().map(p => [DB.byId[p[0]], DB.byId[p[1]]]).filter(p => p[0].pl !== "5H" && p[1].pl !== "5H");
  const order = ["ngoai_tinh", "tu_cat", "thieu_toa_do", "lech_dien_tich", "thieu_diem", "sai_xa"];
  const tone = k => ["ngoai_tinh", "tu_cat"].includes(k) ? "overdue" : "warn";
  el.innerHTML = `
    <div class="kpi-row">
      <div class="section-label">Kết quả kiểm tra tự động</div>
      ${order.map(k => `<div class="kpi-card k-${groups[k] ? tone(k) : "done"} clickable-insight" data-jump="${k}" role="button" tabindex="0">
        <div class="kpi-head"><span class="kpi-badge">${icon(tone(k) === "overdue" ? "i-alert-octagon" : "i-alert-triangle")}</span><span class="kpi-label">${CB_TEN[k]}</span></div>
        <div class="kpi-value">${(groups[k] || []).length}</div><div class="kpi-sub">khu vực</div></div>`).join("")}
    </div>
    <div class="card"><div class="card-row"><div><h3 class="card-title">Phạm vi kiểm tra</h3>
      <p class="card-sub" style="margin:0">Tọa độ ngoài phạm vi tỉnh (thường do gõ thiếu/thừa chữ số), ranh giới tự cắt, diện tích tính từ tọa độ lệch so với Biểu, xã ghi trong Biểu khác xã chứa tọa độ
      (theo địa giới 75 xã, phường), các khu vực có ranh giới chồng lấn (không tính PL 5H: <strong>${ov.length}</strong> cặp). Kết quả để đối chiếu hồ sơ gốc — phần mềm không tự sửa dữ liệu.</p></div>
      <button class="btn primary" id="r-xlsx">Xuất Excel kết quả rà soát</button></div></div>
    ${order.filter(k => groups[k]).map(k => `<div class="panel" id="rv-${k}"><h3>${icon(tone(k) === "overdue" ? "i-alert-octagon" : "i-alert-triangle")}${CB_TEN[k]} <span class="alert-count">${groups[k].length}</span></h3>
      <div class="table-scroll" style="max-height:420px"><table class="list-table"><thead><tr><th>Mã</th><th>Tên mỏ</th><th>Nội dung</th><th>Vị trí trong Excel</th></tr></thead><tbody>
      ${groups[k].map(({ m, c }) => `<tr class="clickable" tabindex="0" data-id="${m.id}"><td><span class="badge pl-badge">${esc(maHien(m))}</span></td><td class="name-cell">${esc(m.ten)}</td><td>${esc(c.msg)}</td><td class="muted">${esc(m.sheet)} · dòng ${m.row}</td></tr>`).join("")}</tbody></table></div></div>`).join("")}
    <div class="panel" id="rv-overlap"><h3>${icon("i-layers")}Khu vực chồng lấn ranh giới <span class="alert-count">${ov.length}</span></h3>${ov.length ? `<div class="table-scroll" style="max-height:420px"><table class="list-table"><thead><tr><th>Khu vực 1</th><th>Khu vực 2</th></tr></thead><tbody>
      ${ov.map(p => `<tr>${p.map(m => `<td><a href="#" class="lnk" data-open="${m.id}">${esc(maHien(m))}</a> ${esc(m.ten)}</td>`).join("")}</tr>`).join("")}</tbody></table></div>` : '<div class="empty-note">Không có.</div>'}</div>`;
  $$("tr[data-id]", el).forEach(r => activate(r, () => openDetail(r.dataset.id, "canhbao")));
  $$("[data-open]", el).forEach(a => a.onclick = e => { e.preventDefault(); openDetail(a.dataset.open, "canhbao"); });
  $$("[data-jump]", el).forEach(c => activate(c, () => { const t = $("#rv-" + c.dataset.jump); if(t) t.scrollIntoView({ behavior: "smooth", block: "start" }); }));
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
  toast("Đã tạo KMZ " + list.length + " mỏ/điểm — mở bằng Google Earth, QGIS hoặc Google My Maps");
}
function exportKmzLoai(){
  const list = DB.mines.filter(m => m.parts.length); const theoDoi = {}; list.forEach(m => theoDoi[m.id] = { tinhTrang: tinhTrang(m) });
  download("mo-khoang-san-theo-loai-" + today() + ".kmz", new Blob([K.buildKmz(list, { ten: "Mỏ khoáng sản tỉnh Sơn La — theo loại", nhomTheo: "loai", colors: COLORS, theoDoi, diemGoc: true })]));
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
  el.innerHTML = `<div class="grid-2">
  <div class="card"><h3 class="card-title">Bảng tọa độ điểm góc</h3>
    <p class="card-sub">Mỗi dòng: <strong>tên điểm, X, Y</strong> — cách nhau bằng Tab, dấu chấm phẩy hoặc khoảng trắng; số kiểu 2.356.109,25 hoặc 2356109.25 đều được.
    Dòng chữ không có số (ví dụ “Khu 2”) mở một khu mới. X là tọa độ Bắc (~2,3 triệu), Y là tọa độ Đông (~0,5 triệu); gõ đảo hai cột công cụ tự nhận ra.</p>
    <div class="field-grid">
      <div style="grid-column:1/-1"><label>Tên khu vực</label><input type="text" id="t-ten" value="Khu vực mỏ"></div>
      <div><label>Kinh tuyến trục</label><select id="t-ktt">${kttOpt.map(o => `<option value="${o[0]}"${o[0] === 104 ? " selected" : ""}>${o[1]}</option>`).join("")}<option value="khac">Khác...</option></select></div>
      <div><label>Múi chiếu</label><select id="t-mui"><option value="0.9999">Múi 3° (k = 0,9999)</option><option value="0.9996">Múi 6° (k = 0,9996)</option></select></div>
      <div><label>Kinh tuyến trục khác (độ thập phân)</label><input type="text" id="t-ktt2" placeholder="vd 105,25" disabled></div>
    </div>
    <textarea class="coords" id="t-in" spellcheck="false" placeholder="Khu 1&#10;1	2356109	500306&#10;2	2356158	500318&#10;3	2356114	500416&#10;4	2356166	500479"></textarea>
    <div class="toolbar" style="margin-top:10px"><button class="btn primary" id="t-kmz">Tải KMZ</button><button class="btn" id="t-kml">Tải KML</button><button class="btn" id="t-copy">Sao chép bảng WGS84</button></div>
    <div id="t-out"></div>
  </div>
  <div class="card"><h3 class="card-title">Xem trước trên bản đồ</h3><div id="tool-map"></div>
    <h3 class="card-title" style="margin-top:16px">Đổi 1 điểm WGS84 → VN-2000</h3>
    <div class="toolbar"><input type="text" id="t-lat" placeholder="Vĩ độ, vd 21,3270" style="min-width:140px;flex:0 1 160px"><input type="text" id="t-lon" placeholder="Kinh độ, vd 103,9150" style="min-width:140px;flex:0 1 160px"><button class="btn" id="t-rev">Đổi</button><span id="t-rev-out"></span></div>
    <p class="muted" style="font-size:12px">Tham số chuyển đổi: elipxoit WGS-84, phép chiếu TM, 7 tham số VN-2000 → WGS84 theo Quyết định 05/2007/QĐ-BTNMT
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
  }).catch(e => $("#tool-map").innerHTML = `<div class="empty-note">${esc(e.message)}</div>`);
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
  out.innerHTML = m.canhBao.filter(c => c.loai !== "ngoai_tinh" || Math.abs(ktt() - 104) < 0.01).map(c => `<div class="inline-warn">${esc(c.msg)}</div>`).join("") +
    `<div class="list-count" style="margin-top:12px">${m.parts.length} khu · ${m.parts.reduce((s, p) => s + p.pts.length, 0)} điểm${m.dienTichTinh != null ? " · diện tích <strong>" + fmt(m.dienTichTinh, 4) + "</strong> ha" : ""}</div>` +
    m.parts.map(p => `<h4 class="pane-sub">${esc(p.label || "Ranh giới")}${p.dienTichTinh != null ? ` <span class="muted">— ${fmt(p.dienTichTinh, 4)} ha</span>` : ""}</h4><table class="coord-table"><thead><tr><th>Điểm</th><th class="num">X</th><th class="num">Y</th><th class="num">Vĩ độ</th><th class="num">Kinh độ</th></tr></thead><tbody>
      ${p.pts.map(q => `<tr><td>${esc(q.ten)}</td><td class="num">${fmt(q.x, 3)}</td><td class="num">${fmt(q.y, 3)}</td><td class="num">${q.lat.toFixed(7)}</td><td class="num">${q.lon.toFixed(7)}</td></tr>`).join("")}</tbody></table>`).join("");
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
  el.innerHTML = `<div class="grid-2">
  <div class="card"><h3 class="card-title">Biểu Excel nguồn</h3>
    <p class="card-sub">Đang dùng: <strong>${esc(RAW.nguon || "")}</strong> (${esc(RAW.ngay || "")}) — ${custom ? '<span class="status-pill dang">bản nhập trên máy này</span>' : '<span class="status-pill xong">bản nhúng sẵn</span>'}</p>
    <p class="muted" style="font-size:12.5px">Nhập lại Biểu khi có bản cập nhật. Biểu cần giữ cấu trúc các phụ lục hiện hành: hàng tiêu đề có “Thứ tự/TT”, cột “Tên mỏ…”, cột tọa độ “VN-2000…” (X, Y),
    các khu ghi “Khu …” ở cột tên điểm. Mã mỏ = phụ lục-mục-thứ tự, nên thông tin theo dõi vẫn giữ nếu thứ tự không đổi.</p>
    <div class="toolbar"><label class="btn primary file-btn">${icon("i-upload", "ic-sm")} Chọn tệp Biểu Excel<input type="file" id="d-file" accept=".xlsx,.xls" hidden></label>${custom ? '<button class="btn" id="d-reset">Dùng lại bản nhúng sẵn</button>' : ""}</div>
    <div id="d-preview"></div>
  </div>
  <div class="card"><h3 class="card-title">Theo dõi quản lý</h3>
    <p class="card-sub"><strong>${Object.keys(TD).filter(k => !k.startsWith("__")).length}</strong> mỏ đã có thông tin theo dõi (lưu ở bộ nhớ trình duyệt này). Sao lưu định kỳ ra tệp JSON; khôi phục trên máy khác bằng nút “Khôi phục”.</p>
    ${Object.keys(TD).some(k => k.startsWith("__mat__/")) ? `<div class="inline-warn">${Object.keys(TD).filter(k => k.startsWith("__mat__/")).length} mỏ có thông tin theo dõi không còn trong Biểu đang dùng (đã tách riêng): ${Object.keys(TD).filter(k => k.startsWith("__mat__/")).map(k => esc(k.slice(8) + " " + (TD[k].ten || ""))).slice(0, 10).join("; ")} — xem đủ trong bản sao lưu JSON.</div>` : ""}
    <div class="toolbar"><button class="btn" id="d-bak">Xuất sao lưu (JSON)</button><button class="btn" id="d-res">Khôi phục từ sao lưu…</button></div>
    <h3 class="card-title" style="margin-top:18px">Xuất toàn bộ</h3>
    <div class="toolbar"><button class="btn primary" id="d-kmz">KMZ toàn bộ mỏ</button><button class="btn" id="d-kmz-loai">KMZ nhóm theo loại</button><button class="btn" id="d-xlsx">Excel danh mục + tọa độ</button></div>
    <p class="muted" style="font-size:12px">Địa giới 75 xã, phường dùng để đối chiếu: ${XA_LIST.length} đơn vị — chỉ để hiển thị, đối chiếu vị trí; không thay thế hồ sơ địa giới chính thức.</p>
  </div></div>`;
  $("#d-file").onchange = e => { const f = e.target.files[0]; if(f) importExcel(f); };
  if(custom) $("#d-reset").onclick = () => { if(!confirm("Bỏ Biểu đã nhập trên máy này, dùng lại bản nhúng sẵn?")) return; localStorage.removeItem(LS_RAW); RAW = KS_RAW; loadDb(); toast("Đã dùng lại bản nhúng sẵn"); renderData(); };
  $("#d-bak").onclick = backupTD;
  $("#d-res").onclick = () => $("#restore-input").click();
  $("#d-kmz").onclick = () => exportKmz(DB.mines, "mo-khoang-san-son-la-" + today());
  $("#d-kmz-loai").onclick = exportKmzLoai;
  $("#d-xlsx").onclick = () => exportExcel(DB.mines);
}
function backupTD(){ download("theo-doi-mo-khoang-san-" + today() + ".json", JSON.stringify({ loai: "ks_theo_doi", ngay: today(), data: TD }, null, 1), "application/json"); }
function restoreTD(f){
  f.text().then(t => {
    const j = JSON.parse(t); if(!j || j.loai !== "ks_theo_doi" || typeof j.data !== "object") throw new Error("Tệp không phải bản sao lưu theo dõi mỏ");
    const n = Object.keys(j.data).length;
    if(!confirm("Khôi phục " + n + " mỏ có thông tin theo dõi? Thông tin hiện có của các mỏ trùng mã sẽ bị thay.")) return;
    Object.assign(TD, j.data); lsSet(LS_TD, TD); toast("Đã khôi phục " + n + " mỏ"); updateLicenseCount(); render();
  }).catch(err => toast(err.message, true));
}
// Đối chiếu thông tin theo dõi với Biểu mới: không dựa riêng vào mã (phụ lục-mục-thứ tự) vì Biểu có thể đánh số lại.
// Mỏ khớp khi cùng tên (bỏ dấu, chữ hoa) hoặc tâm cách nhau < 100 m cùng loại khoáng sản.
function khoiTheoDoi(id){ const t = TD[id] || {}, m = DB.byId[id]; return { ten: t.ten || (m && m.ten) || "", pl: t.pl || (m && m.pl) || "", tam: t.tam || (m && m.tam) || null, loai: m ? m.loai : "" }; }
function khoangCachM(a, b){ const dy = (a[0] - b[0]) * 111320, dx = (a[1] - b[1]) * 111320 * Math.cos(a[0] * Math.PI / 180); return Math.hypot(dx, dy); }
function doiChieuTheoDoi(newMines){
  const byId = {}; newMines.forEach(m => byId[m.id] = m);
  const giu = [], chuyen = [], mat = [], daDung = new Set();
  const khop = (k, m) => fold(k.ten) === fold(m.ten) || (k.tam && m.tam && khoangCachM(k.tam, m.tam) < 100 && (!k.loai || k.loai === m.loai));
  Object.keys(TD).filter(id => !id.startsWith("__")).forEach(id => {
    const k = khoiTheoDoi(id), m = byId[id];
    if(m && khop(k, m)){ giu.push(id); daDung.add(id); }
  });
  Object.keys(TD).filter(id => !id.startsWith("__") && !giu.includes(id)).forEach(id => {
    const k = khoiTheoDoi(id);
    const cands = newMines.filter(m => !daDung.has(m.id) && fold(m.ten) === fold(k.ten));
    const c = cands.length === 1 ? cands[0] : (cands.length ? null : (k.tam ? newMines.filter(m => !daDung.has(m.id) && m.tam && khoangCachM(k.tam, m.tam) < 100 && (!k.loai || k.loai === m.loai)) : []).sort((x, y) => khoangCachM(k.tam, x.tam) - khoangCachM(k.tam, y.tam))[0]);
    if(c){ chuyen.push([id, c.id, k.ten]); daDung.add(c.id); } else mat.push([id, k.ten]);
  });
  return { giu, chuyen, mat };
}
function importExcel(file){
  withXlsx(() => file.arrayBuffer().then(buf => {
    const wb = XLSX.read(buf, { type: "array" });
    const raw = { nguon: file.name, ngay: today(), sheets: wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true }) })) };
    const r = K.parseWorkbook(raw.sheets);
    const dc = doiChieuTheoDoi(r.mines);
    if(current !== "data") show("data");
    $("#d-preview").innerHTML = `<div class="inline-warn" style="margin-top:12px">Đọc được <strong>${r.mines.length}</strong> khu vực mỏ/điểm từ ${r.phuLuc.length} phụ lục: ${r.phuLuc.map(p => p.code + " (" + p.soMo + ")").join(", ")}.
      ${r.issues.length ? "<br>Bỏ qua: " + r.issues.map(i => esc(i.sheet)).join(", ") : ""}
      ${dc.giu.length + dc.chuyen.length + dc.mat.length ? `<br>Thông tin theo dõi: <strong>${dc.giu.length}</strong> mỏ giữ nguyên mã${dc.chuyen.length ? `, <strong>${dc.chuyen.length}</strong> mỏ đổi mã (nhận lại theo tên/vị trí)` : ""}${dc.mat.length ? `, <strong>${dc.mat.length}</strong> mỏ không tìm thấy trong Biểu mới` : ""}.` : ""}</div>
      ${dc.chuyen.length ? `<details class="dc-list" open><summary>Mỏ đổi mã — thông tin theo dõi sẽ chuyển theo (${dc.chuyen.length})</summary><ul>${dc.chuyen.map(c => `<li>${esc(c[0])} → <strong>${esc(c[1])}</strong> · ${esc(c[2])}</li>`).join("")}</ul></details>` : ""}
      ${dc.mat.length ? `<details class="dc-list" open><summary>Không tìm thấy trong Biểu mới (${dc.mat.length}) — thông tin được tách riêng, không gắn vào mỏ nào</summary><ul>${dc.mat.map(c => `<li>${esc(c[0])} · ${esc(c[1])}</li>`).join("")}</ul></details>` : ""}
      <p class="muted" style="font-size:12px">Khi bấm “Dùng Biểu này”, phần mềm tự tải về bản sao lưu thông tin theo dõi hiện có (JSON) trước khi áp dụng.</p>
      <button class="btn primary" id="d-apply">Dùng Biểu này</button>`;
    $("#d-apply").onclick = () => {
      if(Object.keys(TD).length) backupTD();
      const moi = {};
      dc.giu.forEach(id => moi[id] = TD[id]);
      dc.chuyen.forEach(([cu, nw]) => moi[nw] = Object.assign({}, TD[cu], { maCu: cu }));
      dc.mat.forEach(([id]) => moi["__mat__/" + id] = Object.assign({}, TD[id], { maCu: id }));
      Object.keys(TD).filter(id => id.startsWith("__")).forEach(id => moi[id] = TD[id]);
      if(!lsSet(LS_RAW, raw)) return;
      TD = moi; lsSet(LS_TD, TD); RAW = raw; loadDb();
      toast("Đã cập nhật dữ liệu từ " + file.name + (dc.chuyen.length ? " — chuyển theo dõi " + dc.chuyen.length + " mỏ đổi mã" : ""));
      renderData();
    };
  }).catch(e => toast("Không đọc được tệp Excel: " + e.message, true)));
}

// ---------------- Khởi động ----------------
window.openDetail = openDetail; window.exportKmz = exportKmz; window.renderMap = renderMap; window.DB_ = () => DB; window.KS_TEST = { doiChieuTheoDoi, today, setTD: t => { TD = t; } };
function wireShell(){
  $$(".tab-btn[data-view]").forEach(b => b.onclick = () => show(b.dataset.view));
  $$(".home-logo").forEach(b => b.onclick = () => show("overview"));
  $("#side-toggle").onclick = () => setSideOpen(!$("#side-nav").classList.contains("is-open"));
  $("#side-backdrop").onclick = () => setSideOpen(false);
  const isDark = () => document.documentElement.getAttribute("data-theme") === "dark";
  $("#btn-theme").onclick = () => setTheme(isDark() ? "light" : "dark");
  $("#btn-theme").innerHTML = icon(isDark() ? "i-sun" : "i-moon");
  $("#app-today").textContent = new Date().toLocaleDateString("vi-VN", { weekday: "long", day: "2-digit", month: "2-digit", year: "numeric" });
  const gs = $("#global-search"); gs.value = F.q;
  wireSuggest(gs);
  document.addEventListener("keydown", e => {
    if(e.key === "Escape"){ if($("#modal-root").innerHTML) closeDetail(); else { $("#app-menu").hidden = true; setSideOpen(false); } }
    if(e.key === "/" && !/INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName)){ e.preventDefault(); gs.focus(); }
  });
  const mb = $("#app-menu-btn"), menu = $("#app-menu");
  mb.onclick = e => { e.stopPropagation(); menu.hidden = !menu.hidden; mb.setAttribute("aria-expanded", String(!menu.hidden)); };
  document.addEventListener("click", e => { if(!menu.hidden && !menu.contains(e.target)){ menu.hidden = true; mb.setAttribute("aria-expanded", "false"); } });
  $$("[data-menu]", menu).forEach(b => b.onclick = () => { menu.hidden = true;
    ({ import: () => { show("data"); $("#d-file").click(); }, excel: () => exportExcel(DB.mines), "kmz-loai": exportKmzLoai, backup: backupTD, about: openAboutModal, install: installApp, restore: () => $("#restore-input").click() })[b.dataset.menu](); });
  $("#restore-input").onchange = e => { const f = e.target.files[0]; e.target.value = ""; if(f) restoreTD(f); };
  $("#side-install-nav").onclick = () => { setSideOpen(false); installApp(); };
  $("#side-about").onclick = openAboutModal; $("#side-about-nav").onclick = () => { setSideOpen(false); openAboutModal(); };
  $("#btn-kmz-all").onclick = () => exportKmz(DB.mines, "mo-khoang-san-son-la-" + today());
  window.addEventListener("hashchange", () => { const v = (location.hash.match(/^#\/(\w+)/) || [])[1]; if(v && v !== current) show(v); });
}
// ---------------- Giới thiệu, bản quyền (cùng mẫu phần mềm theo dõi dự án đầu tư) ----------------
// Hộp giới thiệu tác giả, bản quyền — không phải cơ chế khóa giấy phép.
const APP_VERSION = ["1.0", "18/12/2026"];
function openAboutModal(){
  const root = $("#confirm-root");
  root.innerHTML = `
    <div class="overlay" id="about-overlay" style="z-index:210;">
      <div class="confirm-box" role="dialog" aria-modal="true" aria-labelledby="about-title" style="max-width:650px;width:min(94vw,650px);text-align:left;max-height:90vh;overflow-y:auto;padding:0;">
        <div style="display:flex;align-items:center;justify-content:space-between;padding:16px 20px;border-bottom:1px solid var(--border);">
          <h3 id="about-title" style="margin:0;">Giới thiệu, bản quyền</h3>
          <button class="btn small" id="about-x" type="button" aria-label="Đóng hộp giới thiệu" style="border:0;background:none;">✕</button>
        </div>
        <div style="padding:6px 20px 18px;">
          <div class="about-head">
            <div class="about-mark">${icon("i-app")}</div>
            <div><div class="about-name">Phần mềm quản lý mỏ khoáng sản tỉnh Sơn La</div>
              <div class="about-sub">Hỗ trợ theo dõi khu vực mỏ, ranh giới trên bản đồ, giấy phép và thời hạn khai thác.</div></div>
          </div>
          <dl class="about-grid">
            <dt>Phiên bản</dt><dd><b>${APP_VERSION[0]}</b> · bản cập nhật ngày ${APP_VERSION[1]}</dd>
            <dt>Tác giả, bản quyền</dt><dd><b>Lê Tùng Lâm</b> – Sở Nông nghiệp và Môi trường tỉnh Sơn La</dd>
            <dt>Liên hệ</dt><dd>Điện thoại: <a href="tel:0987559092"><b>0987559092</b></a></dd>
            <dt>Mục đích sử dụng</dt><dd>Theo dõi, tổng hợp và hỗ trợ quản lý các khu vực mỏ, điểm khoáng sản trên địa bàn tỉnh Sơn La.</dd>
          </dl>
          <p class="about-note about-copyright"><b>© 2026 Lê Tùng Lâm. All rights reserved.</b><br>Phần mềm được bảo hộ quyền tác giả. Nghiêm cấm sao chép, sửa đổi, phân phối, dịch ngược hoặc khai thác thương mại khi chưa được chủ sở hữu cho phép.</p>
          <p class="about-note">Nội dung và số liệu trong phần mềm cần được kiểm tra với hồ sơ, văn bản gốc trước khi sử dụng chính thức. Ranh giới mỏ vẽ từ tọa độ VN-2000 của Biểu quy hoạch, địa giới 75 xã, phường chỉ để hiển thị và đối chiếu vị trí, không thay thế hồ sơ địa giới hành chính chính thức. Thông tin theo dõi quản lý được lưu trên trình duyệt của thiết bị đang dùng.</p>
        </div>
        <div style="display:flex;justify-content:flex-end;padding:12px 20px;border-top:1px solid var(--border);">
          <button class="btn primary" id="about-close" type="button">Đóng</button>
        </div>
      </div>
    </div>`;
  const close = () => { root.innerHTML = ""; };
  $("#about-x").onclick = close; $("#about-close").onclick = close;
  const ovl = $("#about-overlay"); let down = false;
  ovl.addEventListener("mousedown", e => down = e.target === ovl); ovl.addEventListener("click", e => { if(e.target === ovl && down) close(); });
  ovl.addEventListener("keydown", e => { if(e.key === "Escape"){ e.stopPropagation(); close(); } });
  $("#about-x").focus();
}

// ---------------- Cài ứng dụng (PWA) — cùng cách làm với phần mềm theo dõi dự án đầu tư ----------------
// Chỉ chạy khi mở qua http(s) (Vercel); mở tệp trực tiếp (file://) thì bỏ qua.
let pwaInstallEvt = null;
const isStandaloneApp = () => (window.matchMedia && matchMedia("(display-mode: standalone)").matches) || navigator.standalone === true;
const isIOS = () => /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
function registerPwa(){
  if(!("serviceWorker" in navigator) || !/^https?:$/.test(location.protocol)) return;
  const hadController = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register("sw.js").catch(e => console.warn("Không đăng ký được service worker", e));
  let shown = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if(!hadController || shown) return;
    shown = true; toast("Đã có phiên bản phần mềm mới.", false, { actionLabel: "Tải lại", onAction: () => location.reload(), duration: 0 });
  });
}
window.addEventListener("beforeinstallprompt", e => { e.preventDefault(); pwaInstallEvt = e; });
window.addEventListener("appinstalled", () => { pwaInstallEvt = null; toast("Đã cài ứng dụng — mở từ biểu tượng “Mỏ KS Sơn La” trên màn hình chính."); });
async function installApp(){
  if(isStandaloneApp()){ toast("Bạn đang dùng bản đã cài trên máy."); return; }
  if(pwaInstallEvt){ pwaInstallEvt.prompt(); try{ await pwaInstallEvt.userChoice; }catch(e){} pwaInstallEvt = null; return; }
  const ios = isIOS(), root = $("#confirm-root");
  root.innerHTML = `<div class="overlay" id="inst-overlay" style="z-index:210;"><div class="confirm-box" role="dialog" aria-modal="true" aria-labelledby="inst-title" style="max-width:560px;width:min(94vw,560px);text-align:left;padding:0;">
    <div style="display:flex;align-items:center;justify-content:space-between;padding:16px 20px;border-bottom:1px solid var(--border);"><h3 id="inst-title" style="margin:0;">Cài ứng dụng lên máy</h3>
      <button class="btn small" id="inst-x" type="button" aria-label="Đóng" style="border:0;background:none;">✕</button></div>
    <div style="padding:10px 20px 18px;font-size:13.5px;line-height:1.55">
      <p style="margin:0 0 8px;">Cài để mở phần mềm từ màn hình chính như một ứng dụng: mở nhanh, toàn màn hình, xem được danh sách mỏ, chi tiết và ranh giới khi mất sóng (nền ảnh vệ tinh cần có mạng).</p>
      ${location.protocol === "file:" ? `<p class="muted">Bạn đang mở tệp trực tiếp trên máy — hãy mở địa chỉ https://quanlykhoangsan.vercel.app để cài.</p>` : ""}
      <div class="help-sec">${ios ? "iPhone / iPad (Safari)" : "Điện thoại Android (Chrome)"}</div>
      <ol style="margin:4px 0 8px;padding-left:20px">${ios
        ? `<li>Mở trang bằng <b>Safari</b>.</li><li>Bấm nút <b>Chia sẻ</b> (ô vuông có mũi tên lên).</li><li>Chọn <b>Thêm vào MH chính</b> → <b>Thêm</b>.</li>`
        : `<li>Mở trang bằng <b>Chrome</b>.</li><li>Bấm menu <b>⋮</b> → <b>Cài đặt ứng dụng</b> (hoặc <b>Thêm vào màn hình chính</b>).</li>`}</ol>
      <div class="help-sec">Máy tính (Chrome, Edge)</div>
      <ul style="margin:4px 0 0;padding-left:20px"><li>Bấm biểu tượng <b>Cài đặt</b> ở cuối thanh địa chỉ, hoặc menu → <b>Cài đặt trang này dưới dạng ứng dụng</b>.</li></ul>
    </div>
    <div style="display:flex;justify-content:flex-end;padding:12px 20px;border-top:1px solid var(--border);"><button class="btn primary" id="inst-close" type="button">Đóng</button></div></div></div>`;
  const close = () => { root.innerHTML = ""; };
  $("#inst-x").onclick = close; $("#inst-close").onclick = close;
  $("#inst-overlay").addEventListener("click", e => { if(e.target.id === "inst-overlay") close(); });
  $("#inst-overlay").addEventListener("keydown", e => { if(e.key === "Escape"){ e.stopPropagation(); close(); } });
  $("#inst-x").focus();
}

// ---------------- Ô tìm kiếm: gợi ý tên mỏ, xã, loại khoáng sản khi gõ ----------------
function suggestItems(q){
  const f = fold(q); if(f.length < 2) return [];
  const score = t => { const x = fold(t); const i = x.indexOf(f); return i < 0 ? -1 : (i === 0 ? 0 : (x[i - 1] === " " ? 1 : 2)); };
  const pick = (arr, n) => arr.map(o => Object.assign(o, { s: score(o.match || o.label) })).filter(o => o.s >= 0).sort((a, b) => a.s - b.s || a.label.localeCompare(b.label, "vi")).slice(0, n);
  const xaCount = {}; DB.mines.forEach(m => new Set((m.xaBanDo && m.xaBanDo.length ? m.xaBanDo : m.xa.map(xaChuan)).filter(Boolean)).forEach(x => xaCount[x] = (xaCount[x] || 0) + 1));
  const loaiCount = {}; DB.mines.forEach(m => loaiCount[m.loai] = (loaiCount[m.loai] || 0) + 1);
  const xa = pick(XA_LIST.map(x => ({ kind: "xa", label: x.ten, val: x.ten, sub: (xaCount[x.ten] || 0) + " mỏ" })), 6);
  const loai = pick(Object.keys(loaiCount).map(l => ({ kind: "loai", label: l, val: l, sub: loaiCount[l] + " mỏ" })), 4);
  const mo = pick(DB.mines.map(m => ({ kind: "mo", label: m.ten, val: m.id, match: m.ten + " " + maHien(m), sub: maHien(m) + " · " + m.loai })), 7);
  return xa.concat(loai, mo);
}
function wireSuggest(gs){
  const box = document.createElement("div"); box.className = "search-suggest"; box.id = "search-suggest"; box.setAttribute("role", "listbox"); box.hidden = true;
  gs.closest(".app-search").appendChild(box);
  gs.setAttribute("role", "combobox"); gs.setAttribute("aria-autocomplete", "list"); gs.setAttribute("aria-controls", "search-suggest"); gs.setAttribute("aria-expanded", "false");
  let items = [], sel = -1, gt;
  const close = () => { box.hidden = true; sel = -1; gs.setAttribute("aria-expanded", "false"); };
  const hl = t => { const f = fold(gs.value), x = fold(t), i = x.indexOf(f); return i < 0 ? esc(t) : esc(t.slice(0, i)) + "<mark>" + esc(t.slice(i, i + f.length)) + "</mark>" + esc(t.slice(i + f.length)); };
  const GROUP = { xa: "Xã, phường — lọc danh sách", loai: "Loại khoáng sản — lọc danh sách", mo: "Mỏ — mở chi tiết" };
  const draw = () => {
    items = suggestItems(gs.value);
    if(!items.length){ box.innerHTML = gs.value.trim().length >= 2 ? `<div class="sg-empty">Không có tên mỏ, xã hay loại khoáng sản khớp “${esc(gs.value.trim())}”. Nhấn Enter để tìm trong toàn bộ nội dung.</div>` : ""; box.hidden = !box.innerHTML; gs.setAttribute("aria-expanded", String(!box.hidden)); return; }
    let last = "";
    box.innerHTML = items.map((it, i) => { const g = it.kind !== last ? `<div class="sg-group">${GROUP[it.kind]}</div>` : ""; last = it.kind;
      return g + `<div class="sg-item${i === sel ? " on" : ""}" role="option" data-i="${i}" aria-selected="${i === sel}">${icon(it.kind === "xa" ? "i-map-pin" : it.kind === "loai" ? "i-layers" : "i-pickaxe", "ic-sm")}<span class="sg-main">${hl(it.label)}</span><span class="sg-sub">${esc(it.sub)}</span></div>`; }).join("") +
      `<div class="sg-foot">Enter: tìm “${esc(gs.value.trim())}” trong toàn bộ danh sách · ↑↓ chọn · Esc đóng</div>`;
    box.hidden = false; gs.setAttribute("aria-expanded", "true");
    $$(".sg-item", box).forEach(el => el.addEventListener("mousedown", e => { e.preventDefault(); choose(items[+el.dataset.i]); }));
  };
  const choose = it => {
    close();
    if(it.kind === "mo"){ gs.blur(); openDetail(it.val, "info"); return; }
    gs.value = ""; goList(it.kind === "xa" ? { xa: it.val } : { loai: it.val });
  };
  const runSearch = () => { F.q = gs.value.trim(); saveF(); if(current !== "list" && current !== "map") show("list"); else render(); };
  gs.addEventListener("input", () => { sel = -1; draw(); clearTimeout(gt); gt = setTimeout(runSearch, 250); });
  gs.addEventListener("focus", () => { if(gs.value.trim().length >= 2) draw(); });
  gs.addEventListener("blur", () => setTimeout(close, 120));
  gs.addEventListener("keydown", e => {
    if(e.key === "ArrowDown" || e.key === "ArrowUp"){ if(box.hidden) draw(); if(!items.length) return; e.preventDefault(); sel = (sel + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length; draw(); const on = $(".sg-item.on", box); if(on) on.scrollIntoView({ block: "nearest" }); }
    else if(e.key === "Enter"){ e.preventDefault(); if(sel >= 0 && items[sel]) choose(items[sel]); else { clearTimeout(gt); close(); runSearch(); } }
    else if(e.key === "Escape"){ e.stopPropagation(); close(); }
  });
}

loadDb();
wireShell();
registerPwa();
show((location.hash.match(/^#\/(\w+)/) || [])[1] || "overview");
