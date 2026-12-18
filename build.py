#!/usr/bin/env python3
"""Dựng dashboard quản lý mỏ khoáng sản (1 file HTML) + KMZ ranh giới mỏ.

    python3 build.py [duong-dan/Bieu_QH.xlsx]

- Có đường dẫn Excel: đọc lại Biểu (openpyxl, giá trị đã tính) -> data-bieu-qh.js
- Ghép src/app.html + app-mau.css (CSS gốc của phần mềm dự án đầu tư) + app.css + app.js + ks-core.js + data-bieu-qh.js
  + data-ranh-xa.js (địa giới 75 xã, phường) -> index.html
- Gọi node xuat-kmz.js -> kmz/*.kmz
"""
import datetime
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))


def read(p):
    with open(p, encoding="utf-8") as f:
        return f.read()


def dump_excel(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheets = []
    for ws in wb.worksheets:
        rows = []
        for r in ws.iter_rows(values_only=True):
            r = list(r[:12])
            while r and r[-1] in (None, ""):
                r.pop()
            rows.append([(v.isoformat() if isinstance(v, (datetime.date, datetime.datetime)) else v) for v in r])
        while rows and not rows[-1]:
            rows.pop()
        sheets.append({"name": ws.title, "rows": rows})
    raw = {"nguon": os.path.basename(path), "ngay": datetime.date.today().isoformat(), "sheets": sheets}
    out = os.path.join(HERE, "data-bieu-qh.js")
    with open(out, "w", encoding="utf-8") as f:
        f.write("// Sinh tự động từ " + raw["nguon"] + " bởi build.py — không sửa tay.\n")
        f.write("var KS_RAW = " + json.dumps(raw, ensure_ascii=False, separators=(",", ":")) + ";\n")
        f.write('if(typeof module !== "undefined" && module.exports) module.exports = KS_RAW;\n')
    print("Đã ghi", out, sum(len(s["rows"]) for s in sheets), "dòng")


def build_html():
    tpl = read(os.path.join(HERE, "src", "app.html"))
    parts = {
        "/*@@CSS*/": read(os.path.join(HERE, "src", "app-mau.css")) + "\n" + read(os.path.join(HERE, "src", "app.css")),
        "/*@@CORE*/": read(os.path.join(HERE, "ks-core.js")),
        "/*@@DATA*/": read(os.path.join(HERE, "data-bieu-qh.js")),
        "/*@@XA*/": read(os.path.join(HERE, "data-ranh-xa.js")),
        "/*@@APP*/": read(os.path.join(HERE, "src", "app.js")),
    }
    for k, v in parts.items():
        if k not in tpl:
            sys.exit("Thiếu chỗ chèn " + k + " trong src/app.html")
        tpl = tpl.replace(k, v.replace("</script", "<\\/script"))
    out = os.path.join(HERE, "index.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(tpl)
    print("Đã ghi", out, round(len(tpl.encode("utf-8")) / 1024), "KB")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        dump_excel(sys.argv[1])
    build_html()
    subprocess.run(["node", os.path.join(HERE, "xuat-kmz.js"), os.path.join(HERE, "kmz")], check=True)
