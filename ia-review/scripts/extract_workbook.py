#!/usr/bin/env python3
"""
Extract everything an auditor needs from an Excel audit workpaper:
  1. Every non-empty cell of every sheet (values, not formulas) -> <out>/cells.txt
  2. Every embedded image, with the sheet and cell it is anchored to -> <out>/images/ + <out>/image_map.txt
  3. In-cell pictures (Excel "Place in Cell" images). These show as #VALUE! to
     most libraries. They are mapped to their cell so they can be read.
  4. A montage per sheet so images can be viewed in batches -> <out>/montage_<sheet>.png

Usage: python extract_workbook.py <workbook.xlsx> <out_dir>
Requires: openpyxl, Pillow. No network.

This file contains no backslash character. If a viewer shows one, the viewer
added it: remove it before running.
"""
import sys, os, re, zipfile
from collections import defaultdict

TAB, LF, CR = chr(9), chr(10), chr(13)
WS = "[ " + TAB + LF + chr(11) + chr(12) + CR + "]"  # any white space

def main(path, out):
    os.makedirs(out, exist_ok=True)
    import openpyxl
    from PIL import Image

    wb = openpyxl.load_workbook(path, data_only=True)
    with open(os.path.join(out, "cells.txt"), "w", encoding="utf-8") as f:
        for ws in wb.worksheets:
            f.write(LF + f"===== SHEET {ws.title!r} dims={ws.dimensions}" + LF)
            for row in ws.iter_rows():
                vals = [(c.coordinate, str(c.value).replace(LF, " | ")) for c in row if c.value is not None]
                if vals:
                    f.write(str(vals) + LF)

    z = zipfile.ZipFile(path)
    names = z.namelist()
    imgdir = os.path.join(out, "images"); os.makedirs(imgdir, exist_ok=True)
    for n in names:
        if n.startswith("xl/media/"):
            with open(os.path.join(imgdir, os.path.basename(n)), "wb") as f:
                f.write(z.read(n))

    def rels(name):
        d = {}
        if name in names:
            for m in re.finditer(r"<Relationship [^>]*>", z.read(name).decode("utf-8", "ignore")):
                t = m.group(0)
                i = re.search(r'Id="([^"]+)"', t); tg = re.search(r'Target="([^"]+)"', t)
                if i and tg: d[i.group(1)] = tg.group(1)
        return d

    wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
    sheets = re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="(rId[0-9]+)"', wbxml)
    wbrels = rels("xl/_rels/workbook.xml.rels")
    per_sheet = defaultdict(list)
    lines = []

    for sname, rid in sheets:
        sfile = os.path.basename(wbrels.get(rid, ""))
        srels = rels(f"xl/worksheets/_rels/{sfile}.rels")
        for target in srels.values():
            if "drawings/" not in target: continue
            dname = os.path.basename(target)
            drels = rels(f"xl/drawings/_rels/{dname}.rels")
            dx = z.read(f"xl/drawings/{dname}").decode("utf-8", "ignore")
            for anc in re.findall(r"<(?:[A-Za-z0-9]+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b.*?</(?:[A-Za-z0-9]+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)>", dx, re.S):
                emb = re.search(r'r:embed="(rId[0-9]+)"', anc)
                if not emb: continue
                img = os.path.basename(drels.get(emb.group(1), "?"))
                col = re.search(r"<(?:[A-Za-z0-9]+:)?from>\s*<(?:[A-Za-z0-9]+:)?col>([0-9]+)</(?:[A-Za-z0-9]+:)?col>.*?<(?:[A-Za-z0-9]+:)?row>([0-9]+)</(?:[A-Za-z0-9]+:)?row>", anc, re.S)
                cellref = "?"
                if col:
                    n, letters = int(col.group(1)) + 1, ""
                    while n:
                        n, r = divmod(n - 1, 26)
                        letters = chr(65 + r) + letters
                    cellref = f"{letters}{int(col.group(2))+1}"
                lines.append(TAB.join([sname, "floating", cellref, img]))
                per_sheet[sname].append(img)

    rv_rels = rels("xl/richData/_rels/richValueRel.xml.rels")
    rvrel_order = []
    if "xl/richData/richValueRel.xml" in names:
        rvrel_order = re.findall(r'r:id="(rId[0-9]+)"', z.read("xl/richData/richValueRel.xml").decode("utf-8", "ignore"))
    rv_index = []
    if "xl/richData/rdrichvalue.xml" in names:
        rv_index = re.findall("<rv [^>]*>" + WS + "*<v>([0-9]+)</v>", z.read("xl/richData/rdrichvalue.xml").decode("utf-8", "ignore"))
    for sname, rid in sheets:
        sfile = os.path.basename(wbrels.get(rid, ""))
        sx = z.read(f"xl/worksheets/{sfile}").decode("utf-8", "ignore") if f"xl/worksheets/{sfile}" in names else ""
        for cref, vm in re.findall(r'<c r="([A-Z]+[0-9]+)"[^>]*vm="([0-9]+)"', sx):
            img = "?"
            try:
                relidx = int(rv_index[int(vm) - 1])
                img = os.path.basename(rv_rels.get(rvrel_order[relidx], "?"))
            except Exception:
                pass
            lines.append(TAB.join([sname, "in-cell (shows as #VALUE!)", cref, img]))
            per_sheet[sname].append(img)

    with open(os.path.join(out, "image_map.txt"), "w") as f:
        f.write(TAB.join(["sheet", "kind", "cell", "file"]) + LF + LF.join(lines) + LF)

    for sname, imgs in per_sheet.items():
        ims = []
        for i in dict.fromkeys(imgs):
            fp = os.path.join(imgdir, i)
            if not os.path.exists(fp): continue
            im = Image.open(fp).convert("RGB")
            if im.size[0] < 120 and im.size[1] < 120: continue
            if im.size[0] > 1400:
                im = im.resize((1400, int(1400 * im.size[1] / im.size[0])))
            ims.append(im)
        if not ims: continue
        W = max(i.size[0] for i in ims); H = sum(i.size[1] for i in ims) + 12 * len(ims)
        m = Image.new("RGB", (W, H), "white"); y = 0
        for im in ims:
            m.paste(im, (0, y)); y += im.size[1] + 12
        safe = re.sub(r"[^A-Za-z0-9]+", "_", sname).strip("_")
        m.save(os.path.join(out, f"montage_{safe}.png"))
    print(f"cells -> {out}/cells.txt")
    print(f"image map -> {out}/image_map.txt ({len(lines)} images placed)")
    print(f"montages -> {out}/montage_*.png")

if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__); sys.exit(1)
    main(sys.argv[1], sys.argv[2])
