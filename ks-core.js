/* ks-core.js — lõi xử lý dữ liệu mỏ khoáng sản (dùng chung trình duyệt + Node).
 * - Đọc Biểu Excel quy hoạch khoáng sản (các phụ lục IV, 5A..5M) từ mảng dòng (rows[][]).
 * - Chuyển tọa độ VN-2000 (TM, múi 3°, k0 = 0,9999) <-> WGS84 (tham số 7 bước, QĐ 05/2007/QĐ-BTNMT).
 * - Tính diện tích, rà soát (tự cắt, lệch diện tích, ngoài phạm vi tỉnh, chồng lấn).
 * - Xuất KML/KMZ (zip "store", không cần thư viện).
 */
var KsCore = (function(){
  "use strict";

  // ---------------- Số liệu ----------------
  // Nhận 2351957.683 | "2351957,683" | "2.367.000,57" | "2311158.731"
  function parseNum(v){
    if(v === null || v === undefined || v === "") return NaN;
    if(typeof v === "number") return v;
    var s = String(v).trim().replace(/\s+/g, "");
    if(!s || /[^0-9.,\-]/.test(s)) return NaN;
    var hasDot = s.indexOf(".") >= 0, hasComma = s.indexOf(",") >= 0;
    if(hasDot && hasComma){
      if(s.lastIndexOf(",") > s.lastIndexOf(".")) s = s.replace(/\./g, "").replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if(hasComma){
      s = (s.match(/,/g).length > 1) ? s.replace(/,/g, "") : s.replace(",", ".");
    } else if(hasDot && s.match(/\./g).length > 1){
      s = s.replace(/\./g, "");
    }
    var n = Number(s);
    return isFinite(n) ? n : NaN;
  }

  // ---------------- Hệ tọa độ ----------------
  var A_WGS = 6378137, F_WGS = 1 / 298.257223563;
  var E2 = F_WGS * (2 - F_WGS);
  // VN-2000 -> WGS84 (Position Vector, như +towgs84 của PROJ)
  var TOWGS84 = { tx:-191.90441429, ty:-39.30318279, tz:-111.45032835,
                  rx:-0.00928836, ry:0.01975479, rz:-0.00427372, s:0.252906278 };
  var SEC = Math.PI / 648000, DEG = Math.PI / 180;

  // Kinh tuyến trục cấp tỉnh (TT 973/2001/TT-TCĐC); Sơn La: 104°00'
  var KTT = { "Sơn La":104, "Điện Biên":103, "Lai Châu":103, "Lào Cai":104.75, "Yên Bái":104.75,
              "Hòa Bình":106, "Phú Thọ":104.5, "Thanh Hóa":105 };

  var n = F_WGS / (2 - F_WGS), n2 = n*n, n3 = n2*n;
  var AA = A_WGS / (1 + n) * (1 + n2/4 + n2*n2/64);
  var ALPHA = [n/2 - 2*n2/3 + 5*n3/16, 13*n2/48 - 3*n3/5, 61*n3/240];
  var BETA  = [n/2 - 2*n2/3 + 37*n3/96, n2/48 + n3/15, 17*n3/480];
  var DELTA = [2*n - 2*n2/3 - 2*n3, 7*n2/3 - 8*n3/5, 56*n3/15];

  function tmInverse(N, E, lon0, k0){
    var xi = N / (k0 * AA), eta = (E - 500000) / (k0 * AA);
    var xp = xi, ep = eta, j;
    for(j = 1; j <= 3; j++){
      xp -= BETA[j-1] * Math.sin(2*j*xi) * Math.cosh(2*j*eta);
      ep -= BETA[j-1] * Math.cos(2*j*xi) * Math.sinh(2*j*eta);
    }
    var chi = Math.asin(Math.sin(xp) / Math.cosh(ep));
    var phi = chi;
    for(j = 1; j <= 3; j++) phi += DELTA[j-1] * Math.sin(2*j*chi);
    var lam = lon0 * DEG + Math.atan2(Math.sinh(ep), Math.cos(xp));
    return [phi / DEG, lam / DEG];
  }
  function tmForward(lat, lon, lon0, k0){
    var phi = lat * DEG, dl = (lon - lon0) * DEG;
    var c = 2 * Math.sqrt(n) / (1 + n);
    var t = Math.sinh(atanh(Math.sin(phi)) - c * atanh(c * Math.sin(phi)));
    var xp = Math.atan2(t, Math.cos(dl)), ep = atanh(Math.sin(dl) / Math.sqrt(1 + t*t));
    var xi = xp, eta = ep;
    for(var j = 1; j <= 3; j++){
      xi  += ALPHA[j-1] * Math.sin(2*j*xp) * Math.cosh(2*j*ep);
      eta += ALPHA[j-1] * Math.cos(2*j*xp) * Math.sinh(2*j*ep);
    }
    return [k0 * AA * xi, 500000 + k0 * AA * eta];
  }
  function atanh(x){ return 0.5 * Math.log((1 + x) / (1 - x)); }

  function geoToEcef(lat, lon, h){
    var p = lat * DEG, l = lon * DEG, sp = Math.sin(p);
    var N = A_WGS / Math.sqrt(1 - E2 * sp * sp);
    return [(N + h) * Math.cos(p) * Math.cos(l), (N + h) * Math.cos(p) * Math.sin(l), (N * (1 - E2) + h) * sp];
  }
  function ecefToGeo(X, Y, Z){
    var lon = Math.atan2(Y, X), p = Math.hypot(X, Y);
    var lat = Math.atan2(Z, p * (1 - E2)), h = 0;
    for(var i = 0; i < 8; i++){
      var sp = Math.sin(lat), N = A_WGS / Math.sqrt(1 - E2 * sp * sp);
      h = p / Math.cos(lat) - N;
      lat = Math.atan2(Z, p * (1 - E2 * N / (N + h)));
    }
    return [lat / DEG, lon / DEG, h];
  }
  function helmert(v, sign){
    var T = TOWGS84, k = 1 + sign * T.s * 1e-6;
    var rx = sign * T.rx * SEC, ry = sign * T.ry * SEC, rz = sign * T.rz * SEC;
    var X = v[0], Y = v[1], Z = v[2];
    return [sign*T.tx + k * (X - rz*Y + ry*Z),
            sign*T.ty + k * (rz*X + Y - rx*Z),
            sign*T.tz + k * (-ry*X + rx*Y + Z)];
  }

  /** VN-2000 (X = Bắc, Y = Đông, mét) -> [vĩ độ, kinh độ] WGS84. */
  function vn2000ToWgs84(x, y, opt){
    opt = opt || {};
    var lon0 = opt.lon0 == null ? 104 : opt.lon0, k0 = opt.k0 || 0.9999;
    var g = tmInverse(x, y, lon0, k0);
    var w = ecefToGeo.apply(null, helmert(geoToEcef(g[0], g[1], 0), 1));
    return [w[0], w[1]];
  }
  /** WGS84 -> VN-2000 [X, Y] (lặp 2 lần để khử sai số của phép Helmert ngược). */
  function wgs84ToVn2000(lat, lon, opt){
    opt = opt || {};
    var lon0 = opt.lon0 == null ? 104 : opt.lon0, k0 = opt.k0 || 0.9999;
    var g = ecefToGeo.apply(null, helmert(geoToEcef(lat, lon, 0), -1));
    var xy = tmForward(g[0], g[1], lon0, k0);
    for(var i = 0; i < 2; i++){
      var back = vn2000ToWgs84(xy[0], xy[1], opt);
      var d = tmForward(back[0], back[1], lon0, k0), d0 = tmForward(lat, lon, lon0, k0);
      xy = [xy[0] - (d[0] - d0[0]), xy[1] - (d[1] - d0[1])];
    }
    return xy;
  }
  function toDms(deg){
    var s = deg < 0 ? "-" : ""; deg = Math.abs(deg);
    var d = Math.floor(deg), mf = (deg - d) * 60, m = Math.floor(mf), sec = (mf - m) * 60;
    if(sec >= 59.995){ sec = 0; m++; } if(m >= 60){ m = 0; d++; }
    return s + d + "°" + String(m).padStart(2, "0") + "'" + sec.toFixed(2).padStart(5, "0") + '"';
  }

  // ---------------- Hình học (trên mặt phẳng VN-2000, mét) ----------------
  function ringArea(pts){ // pts [{x,y}] ; trả m² (dương)
    var s = 0, n = pts.length;
    for(var i = 0; i < n; i++){ var a = pts[i], b = pts[(i + 1) % n]; s += a.y * b.x - b.y * a.x; }
    return Math.abs(s) / 2;
  }
  function segInter(p1, p2, p3, p4){
    function o(a, b, c){ var v = (b.y - a.y) * (c.x - b.x) - (b.x - a.x) * (c.y - b.y); return v > 1e-9 ? 1 : (v < -1e-9 ? -1 : 0); }
    var o1 = o(p1, p2, p3), o2 = o(p1, p2, p4), o3 = o(p3, p4, p1), o4 = o(p3, p4, p2);
    return o1 !== o2 && o3 !== o4 && o1 && o2 && o3 && o4;
  }
  function selfIntersects(pts){
    var n = pts.length; if(n < 4) return false;
    for(var i = 0; i < n; i++){
      for(var j = i + 1; j < n; j++){
        if(j === i || (j + 1) % n === i || (i + 1) % n === j) continue;
        if(segInter(pts[i], pts[(i + 1) % n], pts[j], pts[(j + 1) % n])) return true;
      }
    }
    return false;
  }
  function pointInRing(x, y, pts){ // theo trục (x=Bắc, y=Đông)
    var inside = false;
    for(var i = 0, j = pts.length - 1; i < pts.length; j = i++){
      var a = pts[i], b = pts[j];
      if(((a.x > x) !== (b.x > x)) && (y < (b.y - a.y) * (x - a.x) / (b.x - a.x) + a.y)) inside = !inside;
    }
    return inside;
  }
  function bbox(pts){
    var b = [Infinity, Infinity, -Infinity, -Infinity];
    pts.forEach(function(p){ b[0] = Math.min(b[0], p.x); b[1] = Math.min(b[1], p.y); b[2] = Math.max(b[2], p.x); b[3] = Math.max(b[3], p.y); });
    return b;
  }
  function ringsOverlap(A, B){
    var a = bbox(A), b = bbox(B);
    if(a[0] > b[2] || b[0] > a[2] || a[1] > b[3] || b[1] > a[3]) return false;
    for(var i = 0; i < A.length; i++) for(var j = 0; j < B.length; j++)
      if(segInter(A[i], A[(i + 1) % A.length], B[j], B[(j + 1) % B.length])) return true;
    return pointInRing(A[0].x, A[0].y, B) || pointInRing(B[0].x, B[0].y, A);
  }

  // ---------------- Đọc Biểu Excel ----------------
  var SHEET_INFO = {
    "IV": { ten:"Điểm đánh giá tiềm năng KS nhóm III, IV", loai:null },
    "5A": { ten:"Phân tán, nhỏ lẻ", loai:null },
    "5B": { ten:"Nhóm III – Đá làm VLXD thông thường", loai:"Đá làm VLXD thông thường" },
    "5C": { ten:"Nhóm III – Cát, sỏi lòng sông", loai:"Cát, sỏi" },
    "5D": { ten:"Nhóm III – Đá làm cát nhân tạo", loai:"Đá làm cát nhân tạo" },
    "5E": { ten:"Nhóm IV – Đất sét làm gạch ngói", loai:"Đất sét làm gạch ngói" },
    "5F": { ten:"Nhóm III – Nước khoáng, nước nóng", loai:"Nước khoáng, nước nóng" },
    "5G": { ten:"Nhóm III – Than bùn", loai:"Than bùn" },
    "5H": { ten:"Đưa ra khỏi Quy hoạch tỉnh", loai:null },
    "5I": { ten:"Nhóm IV – Đất san lấp", loai:"Đất san lấp" },
    "5K": { ten:"Nhóm I (Quy hoạch của Bộ)", loai:null },
    "5L": { ten:"Nhóm II (Quy hoạch của Bộ)", loai:null },
    "5M": { ten:"Phát hiện, khoanh định bảo vệ", loai:null }
  };
  // Thứ tự = vị trí xuất hiện sớm nhất trong tên ("Đồng - vàng" -> Đồng; "Vàng (đồng)" -> Vàng)
  var LOAI_KW = [
    ["Nước khoáng, nước nóng", /nước\s*(khoáng|nóng)/], ["Than bùn", /than\s*bùn/], ["Than", /(^|[\s(\-])than(?=[\s,)]|$)/],
    ["Vàng", /vàng/], ["Đồng", /(^|[\s(\-])đồng/], ["Chì – kẽm", /chì|kẽm/], ["Niken", /nik?ken|nikel/],
    ["Sắt", /(^|[\s(\-])sắt(?=[\s,)]|$)/], ["Đa kim", /đa\s*kim/], ["Đất hiếm", /đất hiếm/], ["Mangan", /mangan/],
    ["Antimon", /antimon/], ["Thiếc", /thiếc/], ["Wolfram", /wolfram/], ["Molipden", /molip/],
    ["Đá mỹ nghệ, serpentinit", /serpentin|mỹ nghệ|đá hoa/], ["Felspat", /felspat|fenspat/],
    ["Cao lanh (kaolin)", /cao\s*lanh|kaolin/], ["Thạch anh", /thạch anh/], ["Thạch cao", /thạch cao/],
    ["Dolomit, magnezit", /[dđ]olomit|magnezit/], ["Phosphorit, apatit", /phosphorit|photphorit/], ["Amiăng (asbest)", /asbest|amiăng/],
    ["Pyrit", /pyrit/], ["Urani – thori", /uran/], ["Alit", /(^|\s)alit/],
    ["Nguyên liệu xi măng", /phụ gia xi măng|tuf vôi/], ["Đá ốp lát", /ốp lát|phiến lợp|bazan|gabro|peridotit|travectin/], ["Talc", /talc/], ["Barit", /barit/], ["Fluorit", /fluorit/],
    ["Apatit", /apatit/], ["Graphit", /graphit/], ["Đá làm cát nhân tạo", /đá làm cát|cát nhân tạo/],
    ["Đất san lấp", /san lấp/], ["Đất sét làm gạch ngói", /sét/], ["Cát, sỏi", /cát|sỏi/],
    ["Đá làm VLXD thông thường", /đá vôi|(^|[\s(\-])đá(?=[\s,)]|$)/]
  ];
  function loaiTuTen(s){
    s = String(s || "").toLowerCase();
    var best = null, pos = Infinity;
    LOAI_KW.forEach(function(k){ var m = s.match(k[1]); if(m && m.index < pos){ pos = m.index; best = k[0]; } });
    return best;
  }
  function sheetCode(name){
    var m = String(name).match(/^\s*P(?:L)?\s*(IV|5\s*[A-Z])\b/i);
    return m ? m[1].replace(/\s+/g, "").toUpperCase() : String(name).trim();
  }
  function txt(v){ return v === null || v === undefined ? "" : String(v).replace(/\s+/g, " ").trim(); }
  function norm(s){ return txt(s).toLowerCase(); }

  /** Tách chuỗi xã: "23,Xã Mường Bú;\n24, Xã Chiềng Hoa" -> ["Xã Mường Bú","Xã Chiềng Hoa"] */
  function parseXa(s){
    s = String(s == null ? "" : s);
    if(!s.trim()) return [];
    return s.replace(/(^|[;,\n])\s*\d+\s*,/g, "$1|").split(/[|;\n]/).map(function(t){
      t = t.replace(/\s+/g, " ").replace(/^[,\s]+|[,\s]+$/g, "");
      if(!t) return "";
      t = t.replace(/^(xã|phường)\s+/i, function(m, p){ return p.charAt(0).toUpperCase() + p.slice(1).toLowerCase() + " "; });
      return t.replace(/(\s)(\S)/g, function(m, a, b){ return a + b.toUpperCase(); }).replace(/^(\S)/, function(c){ return c.toUpperCase(); });
    }).filter(Boolean);
  }

  function findCols(rows){
    // Hàng tiêu đề: hàng đầu (trong 6 hàng) có ô đầu "Thứ tự"/"TT"
    var h = -1;
    for(var i = 0; i < Math.min(rows.length, 8); i++){ if(/^(thứ tự|tt)$/i.test(txt(rows[i] && rows[i][0]))){ h = i; break; } }
    if(h < 0) return null;
    var head = rows[h] || [], sub = rows[h + 1] || [], c = { headRow:h };
    head.forEach(function(v, j){
      var s = norm(v);
      if(!s) return;
      if(c.ten == null && /^tên (mỏ|đề án)/.test(s)) c.ten = j;
      else if(c.xa == null && (/^xã$/.test(s) || /^vị trí/.test(s))) c.xa = j;
      else if(c.diem == null && (/^stt$/.test(s) || /^tên điểm/.test(s))) c.diem = j;
      else if(c.x == null && (/vn[\s-]*2000/.test(s) || /tọa độ|toạ độ/.test(s))) { c.x = j; c.y = j + 1; }
      else if(c.dt == null && /diện tích/.test(s)) c.dt = j;
      else if(c.ghiChu == null && /ghi chú/.test(s)) c.ghiChu = j;
      else if(/tình trạng/.test(s)) c.tinhTrang = j;
      else if(/loại khoáng sản/.test(s)) c.loai = j;
      else if(/mục tiêu/.test(s)) c.mucTieu = j;
    });
    if(c.dt != null && /phụ trợ/i.test(txt(sub[c.dt + 1]))) c.dtPhuTro = c.dt + 1;
    if(c.ghiChu != null && !txt(head[c.ghiChu + 1])) c.ghiChu2 = c.ghiChu + 1;
    if(c.ten == null || c.x == null) return null;
    return c;
  }

  /**
   * sheets: [{name, rows: any[][]}] -> {mines, phuLuc, issues}
   * opt.lon0, opt.k0: tham số chiếu (mặc định KTT 104°, k0 0,9999)
   */
  function parseWorkbook(sheets, opt){
    opt = opt || {};
    var mines = [], phuLuc = [], issues = [];
    sheets.forEach(function(sh){
      var rows = sh.rows || [], code = sheetCode(sh.name), cols = findCols(rows);
      if(!cols){ issues.push({ sheet:sh.name, msg:"Không nhận dạng được hàng tiêu đề (cột Tên mỏ / tọa độ)" }); return; }
      var info = SHEET_INFO[code] || { ten:sh.name, loai:null };
      var title = txt(rows[0] && rows[0][0]);
      var pl = { code:code, sheet:sh.name, ten:info.ten, tieuDe:title, soMo:0 };
      phuLuc.push(pl);
      var secA = null, secR = null, cur = null, part = null;
      function sectionLabel(){ return [secA, secR].filter(Boolean).map(function(s){ return s.code + ". " + s.ten; }).join(" / "); }
      function newPart(label, dt, row){
        part = { label:label || "", dienTich:isFinite(dt) ? dt : null, pts:[], row:row };
        cur.parts.push(part);
      }
      for(var r = cols.headRow + 1; r < rows.length; r++){
        var row = rows[r] || [];
        var c0 = row[0], tenV = txt(row[cols.ten]);
        var diemV = cols.diem != null ? row[cols.diem] : null;
        var xText = txt(row[cols.x]), X = parseNum(row[cols.x]), Y = parseNum(row[cols.y]);
        var xy2 = xText.match(/^([\d.,]+)\s*[;\/]\s*([\d.,]+)$/); // "X; Y" chung 1 ô
        if(xy2 && !isFinite(Y)){ X = parseNum(xy2[1]); Y = parseNum(xy2[2]); }
        var khuX = (/[a-zà-ỹ]/i.test(xText) && !/chưa có/i.test(xText)) ? xText.replace(/:.*$/, "").trim() : ""; // "Khu 1: 7,69 ha", "Thân quặng 1"
        var dtV = cols.dt != null ? parseNum(row[cols.dt]) : NaN;
        var xaV = cols.xa != null ? txt(row[cols.xa]) : "";
        // Mục: I, II, A, B ...
        if(typeof c0 === "string" && /^[IVXLA-H]{1,4}$/.test(c0.trim()) && tenV){
          var sc = { code:c0.trim(), ten:tenV };
          if(/^[A-H]$/.test(sc.code)){ secA = sc; secR = null; } else secR = sc;
          cur = null; continue;
        }
        var tt = typeof c0 === "number" ? c0 : (/^\d+$/.test(txt(c0)) ? Number(txt(c0)) : null);
        if(tt != null && tenV){
          var secCode = [secA && secA.code, secR && secR.code].filter(Boolean).join("");
          cur = {
            id: code + "-" + (secCode || "0") + "-" + tt, pl:code, sheet:sh.name, row:r + 1,
            section:sectionLabel(), sectionCode:secCode, tt:tt, ten:tenV,
            xaText:xaV, xa:parseXa(xaV),
            loai:(cols.loai != null && txt(row[cols.loai])) ? (loaiTuTen(row[cols.loai]) || txt(row[cols.loai]).replace(/^./, function(c){ return c.toUpperCase(); }))
                 : (info.loai || loaiTuTen(tenV) || (code === "5H" && secR && loaiTuTen(secR.ten)) || "Khác"),
            dienTichBieu:isFinite(dtV) ? dtV : null,
            dienTichPhuTro:cols.dtPhuTro != null && isFinite(parseNum(row[cols.dtPhuTro])) ? parseNum(row[cols.dtPhuTro]) : null,
            ghiChu:[cols.ghiChu != null ? txt(row[cols.ghiChu]) : "", cols.ghiChu2 != null ? txt(row[cols.ghiChu2]) : ""].filter(Boolean).join(" — "),
            tinhTrangBieu:cols.tinhTrang != null ? txt(row[cols.tinhTrang]) : "",
            mucTieu:cols.mucTieu != null ? txt(row[cols.mucTieu]) : "",
            parts:[], canhBao:[]
          };
          if(code === "5H" && secR) cur.loai = loaiTuTen(secR.ten) || cur.loai;
          mines.push(cur); pl.soMo++;
          var dLabel = txt(diemV);
          newPart(/^khu/i.test(dLabel) ? dLabel : khuX, NaN, r + 1);
          if(isFinite(X) && isFinite(Y)) part.pts.push({ ten:dLabel || "1", x:X, y:Y });
          else if(xText && !khuX && !/chưa có tọa độ/i.test(xText)) cur.canhBao.push({ loai:"thieu_toa_do", msg:"Tọa độ không hợp lệ: \"" + xText + "\" (dòng " + (r + 1) + ")" });
          continue;
        }
        if(!cur) continue;
        if(!row.some(function(v){ return txt(v); })){ cur = null; continue; } // dòng trống: hết mỏ
        var dl = txt(diemV);
        if(khuX && !/^khu/i.test(dl)) dl = khuX;
        if(/#REF!/.test(dl) || /#REF!/.test(txt(row[cols.x]))) continue;
        if((/^khu/i.test(dl) || khuX) && !isFinite(X)){ // tiêu đề khu
          if(part && !part.pts.length && (!part.label || part.label === dl)){ part.label = dl; if(isFinite(dtV)) part.dienTich = dtV; part.row = r + 1; }
          else newPart(dl, dtV, r + 1);
          if(xaV) parseXa(xaV).forEach(function(x){ if(cur.xa.indexOf(x) < 0) cur.xa.push(x); });
          continue;
        }
        if(isFinite(X) && isFinite(Y)){
          // Khu mới không ghi nhãn: dòng có diện tích/xã riêng hoặc số hiệu điểm quay lại 1
          if(part.pts.length >= 3 && (isFinite(dtV) || xaV || (dl === "1"))){
            newPart("", dtV, r + 1);
            if(xaV) parseXa(xaV).forEach(function(x){ if(cur.xa.indexOf(x) < 0) cur.xa.push(x); });
          }
          part.pts.push({ ten:dl || String(part.pts.length + 1), x:X, y:Y });
        }
      }
    });
    mines.forEach(function(m){ finalizeMine(m, opt); });
    return { mines:mines, phuLuc:phuLuc, issues:issues };
  }

  // Phạm vi tọa độ VN-2000 bao tỉnh Sơn La (rộng thêm ~5 km)
  var BOUND = { xMin:2265000, xMax:2440000, yMin:385000, yMax:625000 };

  function finalizeMine(m, opt){
    opt = opt || {};
    m.parts = m.parts.filter(function(p){ return p.pts.length; });
    var dtParts = 0, hasPartDt = false;
    m.parts.forEach(function(p, i){
      if(!p.label) p.label = m.parts.length > 1 ? "Khu " + (i + 1) : "";
      p.pts.forEach(function(pt){
        var ll = vn2000ToWgs84(pt.x, pt.y, opt);
        pt.lat = Math.round(ll[0] * 1e8) / 1e8; pt.lon = Math.round(ll[1] * 1e8) / 1e8;
        if(pt.x < BOUND.xMin || pt.x > BOUND.xMax || pt.y < BOUND.yMin || pt.y > BOUND.yMax)
          m.canhBao.push({ loai:"ngoai_tinh", msg:(p.label ? p.label + ", " : "") + "điểm " + pt.ten + " (X=" + pt.x + ", Y=" + pt.y + ") nằm ngoài phạm vi tỉnh — kiểm tra lỗi gõ số" });
      });
      p.kieu = p.pts.length >= 3 ? "vung" : "diem";
      p.dienTichTinh = p.kieu === "vung" ? Math.round(ringArea(p.pts) / 100) / 100 : null; // ha, 2 số lẻ
      if(p.pts.length === 2) m.canhBao.push({ loai:"thieu_diem", msg:(p.label || "Ranh giới") + " chỉ có 2 điểm — thể hiện dạng điểm, chưa khép được vùng" });
      if(p.kieu === "vung" && selfIntersects(p.pts)) m.canhBao.push({ loai:"tu_cat", msg:(p.label || "Ranh giới") + " tự cắt — thứ tự điểm góc có thể bị đảo" });
      if(p.dienTich != null){ hasPartDt = true; dtParts += p.dienTich; }
    });
    if(!m.parts.length) m.canhBao.push({ loai:"thieu_toa_do", msg:"Chưa có tọa độ" });
    m.kieu = m.parts.some(function(p){ return p.kieu === "vung"; }) ? "vung" : (m.parts.length ? "diem" : "khong");
    var tinh = 0; m.parts.forEach(function(p){ if(p.dienTichTinh) tinh += p.dienTichTinh; });
    m.dienTichTinh = m.kieu === "vung" ? Math.round(tinh * 100) / 100 : null;
    if(m.dienTichBieu == null && hasPartDt) m.dienTichBieu = Math.round(dtParts * 1000) / 1000;
    else if(m.dienTichBieu != null && hasPartDt && m.parts[0].dienTich == null && m.parts.length > 1){
      // dòng đầu ghi diện tích khu 1, các khu sau ghi riêng -> cộng
      m.parts[0].dienTich = m.dienTichBieu; m.dienTichBieu = Math.round((m.dienTichBieu + dtParts) * 1000) / 1000;
    }
    if(m.dienTichBieu != null && m.dienTichTinh != null && m.dienTichBieu > 0){
      var lech = (m.dienTichTinh - m.dienTichBieu) / m.dienTichBieu;
      m.lechDienTich = Math.round(lech * 1000) / 10;
      if(Math.abs(lech) > 0.1 && Math.abs(m.dienTichTinh - m.dienTichBieu) > 0.1)
        m.canhBao.push({ loai:"lech_dien_tich", msg:"Diện tích tính từ tọa độ " + fmtNum(m.dienTichTinh, 2) + " ha, lệch " + (lech > 0 ? "+" : "") + m.lechDienTich + "% so với Biểu (" + fmtNum(m.dienTichBieu, 2) + " ha)" });
    }
    var all = [].concat.apply([], m.parts.map(function(p){ return p.pts; }));
    if(all.length){
      var la = 0, lo = 0; all.forEach(function(p){ la += p.lat; lo += p.lon; });
      m.tam = [Math.round(la / all.length * 1e7) / 1e7, Math.round(lo / all.length * 1e7) / 1e7];
    }
    return m;
  }

  /** Cặp mỏ có ranh giới chồng lấn (so trên mặt phẳng VN-2000). */
  function findOverlaps(mines){
    var polys = [];
    mines.forEach(function(m){ m.parts.forEach(function(p){ if(p.kieu === "vung") polys.push({ m:m, p:p, b:bbox(p.pts) }); }); });
    polys.sort(function(a, b){ return a.b[0] - b.b[0]; });
    var out = [], seen = {};
    for(var i = 0; i < polys.length; i++){
      for(var j = i + 1; j < polys.length && polys[j].b[0] <= polys[i].b[2]; j++){
        var A = polys[i], B = polys[j];
        if(A.m === B.m) continue;
        var key = [A.m.id, B.m.id].sort().join("|");
        if(seen[key]) continue;
        if(ringsOverlap(A.p.pts, B.p.pts)){ seen[key] = 1; out.push([A.m.id, B.m.id]); }
      }
    }
    return out;
  }

  // ---------------- KML / KMZ ----------------
  function esc(s){ return String(s == null ? "" : s).replace(/[&<>"]/g, function(c){ return { "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;" }[c]; }); }
  function fmtNum(v, d){
    if(v == null || !isFinite(v)) return "";
    var s = Number(v).toFixed(d == null ? 2 : d), neg = s[0] === "-"; if(neg) s = s.slice(1);
    var p = s.split("."), i = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ".");
    return (neg ? "-" : "") + i + (p[1] ? "," + p[1] : "");
  }
  // màu web "#rrggbb" -> KML "aabbggrr"
  function kmlColor(hex, alpha){
    var h = String(hex || "#e65100").replace("#", "");
    return (alpha || "ff") + h.slice(4, 6) + h.slice(2, 4) + h.slice(0, 2);
  }
  function ringCoords(pts){
    var c = pts.map(function(p){ return p.lon.toFixed(8) + "," + p.lat.toFixed(8) + ",0"; });
    c.push(c[0]);
    return c.join(" ");
  }
  function mineDescription(m, extra){
    var rows = [["Phụ lục", m.pl + (m.section ? " — " + m.section : "")], ["Loại khoáng sản", m.loai], ["Xã, phường", m.xa.join("; ") || m.xaText],
      ["Diện tích theo Biểu (ha)", fmtNum(m.dienTichBieu, 2)], ["Diện tích tính từ tọa độ (ha)", fmtNum(m.dienTichTinh, 2)],
      ["Tình trạng", (extra && extra.tinhTrang) || m.tinhTrangBieu], ["Ghi chú", m.ghiChu]];
    var h = '<table border="1" cellpadding="3" style="border-collapse:collapse;font-size:12px">' +
      rows.filter(function(r){ return r[1]; }).map(function(r){ return "<tr><td><b>" + esc(r[0]) + "</b></td><td>" + esc(r[1]) + "</td></tr>"; }).join("") + "</table>";
    m.parts.forEach(function(p){
      h += "<p><b>" + esc(p.label || "Tọa độ điểm góc") + "</b> (VN-2000, KTT 104°, múi 3°)</p>" +
        '<table border="1" cellpadding="2" style="border-collapse:collapse;font-size:11px"><tr><th>Điểm</th><th>X (m)</th><th>Y (m)</th><th>Vĩ độ</th><th>Kinh độ</th></tr>' +
        p.pts.map(function(pt){ return "<tr><td>" + esc(pt.ten) + "</td><td>" + fmtNum(pt.x, 2) + "</td><td>" + fmtNum(pt.y, 2) + "</td><td>" + pt.lat.toFixed(6) + "</td><td>" + pt.lon.toFixed(6) + "</td></tr>"; }).join("") + "</table>";
    });
    return h;
  }
  function placemark(m, color, extra, opt){
    var geoms = m.parts.map(function(p){
      if(p.kieu === "vung") return "<Polygon><tessellate>1</tessellate><outerBoundaryIs><LinearRing><coordinates>" + ringCoords(p.pts) + "</coordinates></LinearRing></outerBoundaryIs></Polygon>";
      return p.pts.map(function(q){ return "<Point><coordinates>" + q.lon.toFixed(8) + "," + q.lat.toFixed(8) + ",0</coordinates></Point>"; }).join("");
    });
    var nGeom = m.parts.reduce(function(s, p){ return s + (p.kieu === "vung" ? 1 : p.pts.length); }, 0);
    if(!geoms.length) return "";
    var ext = [["Ma", m.id], ["PhuLuc", m.pl], ["TT", m.tt], ["LoaiKS", m.loai], ["Xa", m.xa.join("; ")],
      ["DienTichBieu_ha", m.dienTichBieu], ["DienTichTinh_ha", m.dienTichTinh]].map(function(d){
      return '<Data name="' + d[0] + '"><value>' + esc(d[1] == null ? "" : d[1]) + "</value></Data>"; }).join("");
    var s = "<Placemark><name>" + esc(m.pl + "." + m.tt + " " + m.ten) + "</name>" +
      "<styleUrl>#" + color.styleId + "</styleUrl><description><![CDATA[" + mineDescription(m, extra).replace(/]]>/g, "]] >") + "]]></description>" +
      "<ExtendedData>" + ext + "</ExtendedData>" +
      (nGeom > 1 ? "<MultiGeometry>" + geoms.join("") + "</MultiGeometry>" : geoms[0]) + "</Placemark>";
    if(opt && opt.diemGoc && m.kieu === "vung"){
      s += "<Folder><name>Điểm góc — " + esc(m.ten) + "</name><visibility>0</visibility>" + m.parts.map(function(p){
        return p.kieu !== "vung" ? "" : p.pts.map(function(pt){
          return "<Placemark><name>" + esc(pt.ten) + "</name><visibility>0</visibility><styleUrl>#diemgoc</styleUrl><Point><coordinates>" + pt.lon.toFixed(8) + "," + pt.lat.toFixed(8) + ",0</coordinates></Point></Placemark>";
        }).join("");
      }).join("") + "</Folder>";
    }
    return s;
  }
  var PALETTE = ["#d1495b", "#00798c", "#edae49", "#30638e", "#6a4c93", "#2a9d8f", "#e76f51", "#8d6e63", "#43aa8b", "#b5179e", "#577590", "#f3722c", "#4d908e", "#90be6d", "#c1121f", "#7209b7"];
  function colorFor(key, map){ if(!map[key]) map[key] = PALETTE[Object.keys(map).length % PALETTE.length]; return map[key]; }

  /**
   * Tạo nội dung KML. opt: {ten, nhomTheo:"pl"|"loai", colors:{loai: "#hex"}, theoDoi:{id:{tinhTrang}}, diemGoc}
   */
  function buildKml(mines, opt){
    opt = opt || {};
    var colors = opt.colors || {}, styles = {}, groups = {}, order = [];
    mines.forEach(function(m){
      var col = colorFor(m.loai, colors), sid = "s" + col.replace("#", "");
      styles[sid] = col;
      var g = opt.nhomTheo === "loai" ? m.loai : (m.pl + " — " + ((SHEET_INFO[m.pl] || {}).ten || m.sheet));
      if(!groups[g]){ groups[g] = []; order.push(g); }
      groups[g].push({ m:m, c:{ styleId:sid } });
    });
    var st = Object.keys(styles).map(function(sid){
      return '<Style id="' + sid + '"><LineStyle><color>' + kmlColor(styles[sid]) + "</color><width>2.5</width></LineStyle>" +
        "<PolyStyle><color>" + kmlColor(styles[sid], "55") + "</color></PolyStyle>" +
        "<IconStyle><color>" + kmlColor(styles[sid]) + "</color><scale>1.0</scale><Icon><href>http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href></Icon></IconStyle></Style>";
    }).join("") + '<Style id="diemgoc"><IconStyle><scale>0.6</scale><Icon><href>http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href></Icon></IconStyle><LabelStyle><scale>0.8</scale></LabelStyle></Style>';
    var body = order.map(function(g){
      var bySec = {}, secOrder = [];
      groups[g].forEach(function(it){ var k = opt.nhomTheo === "loai" ? "" : it.m.section; if(!bySec[k]){ bySec[k] = []; secOrder.push(k); } bySec[k].push(it); });
      var inner = secOrder.map(function(k){
        var pm = bySec[k].map(function(it){ return placemark(it.m, it.c, (opt.theoDoi || {})[it.m.id], opt); }).join("");
        return k ? "<Folder><name>" + esc(k) + "</name>" + pm + "</Folder>" : pm;
      }).join("");
      return "<Folder><name>" + esc(g) + " (" + groups[g].length + ")</name>" + inner + "</Folder>";
    }).join("");
    return '<?xml version="1.0" encoding="UTF-8"?>\n<kml xmlns="http://www.opengis.net/kml/2.2"><Document><name>' +
      esc(opt.ten || "Mỏ khoáng sản tỉnh Sơn La") + "</name>" + st + body + "</Document></kml>";
  }

  // Zip "store" (không nén) — đủ cho KMZ; Google Earth/QGIS đọc được.
  var CRC_T = null;
  function crc32(u8){
    if(!CRC_T){ CRC_T = []; for(var n = 0; n < 256; n++){ var c = n; for(var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; CRC_T[n] = c >>> 0; } }
    var crc = 0xFFFFFFFF; for(var i = 0; i < u8.length; i++) crc = CRC_T[(crc ^ u8[i]) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }
  function utf8(s){ return new TextEncoder().encode(s); }
  function zipStore(files){ // [{name, data:string|Uint8Array}]
    var parts = [], central = [], off = 0;
    var d = new Date(), dosT = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1),
        dosD = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    files.forEach(function(f){
      var name = utf8(f.name), data = typeof f.data === "string" ? utf8(f.data) : f.data, crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
      h.setUint16(10, dosT, true); h.setUint16(12, dosD, true); h.setUint32(14, crc, true);
      h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      var c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
      c.setUint16(12, dosT, true); c.setUint16(14, dosD, true); c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true);
      c.setUint16(28, name.length, true); c.setUint32(42, off, true);
      central.push(new Uint8Array(c.buffer), name);
      off += 30 + name.length + data.length;
    });
    var cdSize = central.reduce(function(s, a){ return s + a.length; }, 0);
    var e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, cdSize, true); e.setUint32(16, off, true);
    var all = parts.concat(central, [new Uint8Array(e.buffer)]), total = all.reduce(function(s, a){ return s + a.length; }, 0);
    var out = new Uint8Array(total), p = 0;
    all.forEach(function(a){ out.set(a, p); p += a.length; });
    return out;
  }
  function buildKmz(mines, opt){ return zipStore([{ name:"doc.kml", data:buildKml(mines, opt) }]); }

  /** Đọc bảng tọa độ dán vào: mỗi dòng "[tên điểm] X Y" (tab/khoảng trắng/;). Dòng "Khu ..." mở khu mới. */
  function parseCoordText(text){
    var parts = [], cur = null;
    String(text || "").split(/\r?\n/).forEach(function(line){
      var l = line.trim(); if(!l) return;
      var tok = l.split(/[\t;|]+|\s+/).filter(Boolean);
      var bigIdx = []; tok.forEach(function(t, i){ var v = parseNum(t); if(isFinite(v) && Math.abs(v) > 10000) bigIdx.push(i); });
      if(bigIdx.length >= 2){
        var i1 = bigIdx[bigIdx.length - 2], X = parseNum(tok[i1]), Y = parseNum(tok[bigIdx[bigIdx.length - 1]]);
        if(X < Y){ var t = X; X = Y; Y = t; } // X (Bắc) ~ 2,3 triệu > Y (Đông) ~ 0,5 triệu
        var name = tok.slice(0, i1).join(" ");
        if(!cur){ cur = { label:"", pts:[] }; parts.push(cur); }
        cur.pts.push({ ten:name || String(cur.pts.length + 1), x:X, y:Y });
      } else if(/[a-zà-ỹ]/i.test(l)){
        cur = { label:l, pts:[] }; parts.push(cur);
      }
    });
    return parts.filter(function(p){ return p.pts.length; });
  }

  return {
    parseNum:parseNum, vn2000ToWgs84:vn2000ToWgs84, wgs84ToVn2000:wgs84ToVn2000, toDms:toDms, KTT:KTT,
    ringArea:ringArea, selfIntersects:selfIntersects, ringsOverlap:ringsOverlap, pointInRing:pointInRing,
    parseXa:parseXa, loaiTuTen:loaiTuTen, sheetCode:sheetCode, SHEET_INFO:SHEET_INFO,
    parseWorkbook:parseWorkbook, finalizeMine:finalizeMine, findOverlaps:findOverlaps,
    buildKml:buildKml, buildKmz:buildKmz, zipStore:zipStore, crc32:crc32, fmtNum:fmtNum, kmlColor:kmlColor,
    parseCoordText:parseCoordText, PALETTE:PALETTE, colorFor:colorFor
  };
})();
if(typeof module !== "undefined" && module.exports) module.exports = KsCore;
