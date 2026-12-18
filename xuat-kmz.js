#!/usr/bin/env node
// Xuất KMZ ranh giới mỏ từ data-bieu-qh.js:  node xuat-kmz.js <thư-mục-ra>
// - mo-khoang-san-son-la.kmz: toàn bộ, thư mục theo phụ lục / mục, kèm điểm góc (ẩn sẵn)
// - theo-phu-luc/PL-<mã>.kmz: từng phụ lục
"use strict";
const fs = require("fs"), path = require("path");
const K = require("./ks-core.js"), RAW = require("./data-bieu-qh.js");

const out = process.argv[2] || path.join(__dirname, "kmz");
fs.mkdirSync(path.join(out, "theo-phu-luc"), { recursive: true });
const { mines, phuLuc } = K.parseWorkbook(RAW.sheets);
const co = mines.filter(m => m.parts.length);
const colors = {};
co.forEach(m => K.colorFor(m.loai, colors));

const write = (f, list, ten) => {
  fs.writeFileSync(path.join(out, f), K.buildKmz(list, { ten, colors, diemGoc: true }));
  console.log("  " + f + " — " + list.length + " mỏ/điểm");
};
console.log("Xuất KMZ vào " + out);
write("mo-khoang-san-son-la.kmz", co, "Mỏ khoáng sản tỉnh Sơn La (" + RAW.nguon + ")");
phuLuc.forEach(p => {
  const list = co.filter(m => m.pl === p.code);
  if(list.length) write("theo-phu-luc/PL-" + p.code + ".kmz", list, "Phụ lục " + p.code + " — " + p.ten);
});
