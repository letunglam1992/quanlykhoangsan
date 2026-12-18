// Service worker của phần mềm quản lý mỏ khoáng sản tỉnh Sơn La (PWA: cài lên màn hình chính, mở nhanh, xem khi mất mạng).
// Cùng cách làm với phần mềm theo dõi dự án đầu tư:
// - Trang (index.html, đã nhúng dữ liệu Biểu + ranh giới xã): lấy mạng trước, quá 4 giây hoặc mất mạng -> dùng bản đã lưu.
// - Thư viện CDN có số phiên bản (Leaflet, SheetJS) và phông chữ Google: lấy bản đã lưu trước, chưa có mới tải.
// - Biểu tượng, manifest, tệp KMZ dựng sẵn: dùng bản đã lưu, đồng thời tải lại ngầm.
// - Ô nền bản đồ (ảnh vệ tinh...) KHÔNG lưu: quá nhiều, mất mạng thì bản đồ chỉ còn ranh giới.
// Đổi CACHE_VER khi cần xoá bộ đệm cũ trên máy người dùng.
const CACHE_VER = "v1";
const PAGE_CACHE = "ksl-page-" + CACHE_VER;
const LIB_CACHE = "ksl-lib-" + CACHE_VER;
const CDN_HOSTS = ["cdnjs.cloudflare.com", "cdn.jsdelivr.net", "unpkg.com"];
const FONT_HOSTS = ["fonts.googleapis.com", "fonts.gstatic.com"];
const PRECACHE = ["./", "manifest.webmanifest", "assets/icon-192.png", "assets/icon-512.png"];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(PAGE_CACHE).then((c) => c.addAll(PRECACHE)).catch(() => {}).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys
    .filter((k) => k.startsWith("ksl-") && k !== PAGE_CACHE && k !== LIB_CACHE)
    .map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});

function timeout(ms) { return new Promise((_, rej) => setTimeout(() => rej(new Error("timeout")), ms)); }
async function networkFirst(req) {
  const cache = await caches.open(PAGE_CACHE);
  try {
    const res = await Promise.race([fetch(req), timeout(4000)]);
    if (res && res.ok) cache.put("./", res.clone());
    return res;
  } catch (e) {
    const hit = await cache.match("./");
    if (hit) return hit;
    throw e;
  }
}
async function cacheFirst(req) {
  const cache = await caches.open(LIB_CACHE);
  const hit = await cache.match(req);
  if (hit) return hit;
  const res = await fetch(req);
  if (res && (res.ok || res.type === "opaque")) cache.put(req, res.clone());
  return res;
}
async function staleWhileRevalidate(req) {
  const cache = await caches.open(PAGE_CACHE);
  const hit = await cache.match(req);
  const net = fetch(req).then((res) => { if (res && res.ok) cache.put(req, res.clone()); return res; }).catch(() => hit);
  return hit || net;
}

self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (req.mode === "navigate" && url.origin === self.location.origin) {
    if (/^\/(index\.html)?$/.test(url.pathname)) e.respondWith(networkFirst(req));
    return;
  }
  if ((CDN_HOSTS.includes(url.hostname) && /@?\d+\.\d+/.test(url.pathname)) || FONT_HOSTS.includes(url.hostname)) { e.respondWith(cacheFirst(req)); return; }
  if (url.origin === self.location.origin && (/\/assets\//.test(url.pathname) || /manifest\.webmanifest$/.test(url.pathname) || /\.kmz$/.test(url.pathname))) {
    e.respondWith(staleWhileRevalidate(req));
  }
});
