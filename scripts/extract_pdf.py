# -*- coding: utf-8 -*-
"""投标报价 PDF → 清单表格
用法: python extract_pdf.py <pdf路径> <work_dir>
输出: <work_dir>/items2.json（分部分项）、<work_dir>/measures.json（措施项目）

要点:
- 默认 get_text("text") 会把标点错位，须用 rawdict 字符坐标按 y 聚行。
- 列边界优先读页面矢量线（get_drawings，全文档不到 1 秒）；没有线才退回 find_tables。
  find_tables 一页要两三秒，428 页就是 90 多秒，这是 PDF 慢的唯一原因。
- 每个表格行由横线 y 切分，合并单元格里的多行项目特征才能拼回一条。
"""
import pymupdf
import json
import os
import re
import sys
from concurrent.futures import ProcessPoolExecutor

TOL = 3.5
EDGE_TOL = 3.0
KINDS = ("分部分项", "措施项目")
MINE = {"分部分项": 8, "措施项目": 7}
MIN_LEN = 40.0      # 判定"表格线"的最小长度

_docs = {}


def _doc(path):
    if path not in _docs:
        _docs[path] = pymupdf.open(path)
    return _docs[path]


def page_chars(pg):
    res = []
    for b in pg.get_text("rawdict")["blocks"]:
        for l in b.get("lines", []):
            for s in l.get("spans", []):
                for c in s["chars"]:
                    res.append((c["origin"][1], c["origin"][0], c["c"]))
    res.sort(key=lambda c: (c[0], c[1]))
    return res


def build_text(chars):
    lines = {}
    for y, x, ch in chars:
        key = None
        for k in lines:
            if abs(k - y) <= TOL:
                key = k
                break
        if key is None:
            key = y
        lines.setdefault(key, []).append((x, ch))
    return "\n".join("".join(c for x, c in sorted(lines[k])) for k in sorted(lines))


def unwrap(t):
    m = []
    for ln in [x.strip() for x in (t or "").split("\n") if x.strip()]:
        if m and not re.match(r"^\d+[.、）)]", ln) and not re.match(r"^[（(]\d+[)）]", ln) \
                and not re.match(r"^[一二三四五六七八九十]+[、.]", ln):
            m[-1] += ln
        else:
            m.append(ln)
    return "\n".join(m)


def dedupe(vals):
    out = []
    for v in sorted(vals):
        if not out or v - out[-1] > EDGE_TOL:
            out.append(v)
    return out


def page_geom(pg):
    """返回 (列边界 xs, 行边界 ys)。读矢量线，毫秒级。"""
    xs, ys = {}, {}
    for p in pg.get_drawings():
        for it in p["items"]:
            t = it[0]
            if t == "l":
                a, b = it[1], it[2]
                if abs(a.x - b.x) < 1.0 and abs(a.y - b.y) > MIN_LEN:
                    k = round(a.x, 1)
                    xs[k] = max(xs.get(k, 0.0), abs(a.y - b.y))
                elif abs(a.y - b.y) < 1.0 and abs(a.x - b.x) > MIN_LEN:
                    k = round(a.y, 1)
                    ys[k] = max(ys.get(k, 0.0), abs(a.x - b.x))
            elif t == "re":
                r = it[1]
                if r.height > MIN_LEN:
                    for k in (round(r.x0, 1), round(r.x1, 1)):
                        xs[k] = max(xs.get(k, 0.0), r.height)
                if r.width > MIN_LEN:
                    for k in (round(r.y0, 1), round(r.y1, 1)):
                        ys[k] = max(ys.get(k, 0.0), r.width)
    w = pg.rect.width
    xs2 = [x for x in dedupe(xs.keys()) if -1.5 <= x <= w + 1.5]
    return xs2, dedupe(ys.keys())


def rows_by_lines(ch, ry):
    """按横线 y 切行，返回 [(y0,y1,chars)]"""
    out = []
    for i in range(len(ry) - 1):
        y0, y1 = ry[i] - 1.5, ry[i + 1] + 1.5
        sel = [c for c in ch if y0 <= c[0] <= y1]
        if sel:
            out.append((y0, y1, sel))
    return out


def cells_of(sel, xs):
    cols = {}
    for y, x, c in sel:
        idx = 0
        for i in range(len(xs) - 1):
            if xs[i] - 1 <= x < xs[i + 1] - 1:
                idx = i
                break
        else:
            idx = len(xs) - 2 if x >= xs[-1] - 1 else 0
        cols.setdefault(idx, []).append((y, x, c))
    cells = [unwrap(build_text(cols.get(i, []))) for i in range(len(xs) - 1)]
    cells = [c.replace(" ", "") if re.match(r"^[\d.]+$", c) else c for c in cells]
    # 裁掉首尾整列全空（页面边框线常比表格宽出一条），中间空列保留
    while cells and not cells[0].strip():
        cells.pop(0)
    while cells and not cells[-1].strip():
        cells.pop()
    return cells


def scan_page(task):
    path, pno = task
    pg = _doc(path)[pno]
    ch = page_chars(pg)
    if not ch:
        return []
    head = [l.strip() for l in build_text(ch).split("\n")[:6] if l.strip()]
    if not head:
        return []
    kind = None
    for k in KINDS:
        if k in head[0]:
            kind = k
            break
    if not kind:
        return []
    unit = ""
    for l in head[:4]:
        if l.startswith("工程名称"):
            unit = re.split(r"[：:]", l, maxsplit=1)[-1].strip()

    xs, ry = page_geom(pg)
    rows = []
    if len(xs) >= MINE[kind] and len(ry) >= 3:
        grid = rows_by_lines(ch, ry)
        hdr = None
        for i, (_, _, sel) in enumerate(grid):
            joined = build_text(sel)
            if "项目编码" in joined or "项目名称" in joined:
                hdr = i
        if hdr is not None:
            for _, _, sel in grid[hdr + 1:]:
                cells = cells_of(sel, xs)
                if any(cells):
                    rows.append({"kind": kind, "page": pno + 1, "unit": unit, "cells": cells})
            return rows
        # 没找到表头行就整页按列切（有的表头跨页重复缺失）
        for _, _, sel in grid:
            cells = cells_of(sel, xs)
            if any(cells):
                rows.append({"kind": kind, "page": pno + 1, "unit": unit, "cells": cells})
        return rows

    # 兜底：页面没有矢量线，走 find_tables（慢，但这类页通常不多）
    for tb in pg.find_tables().tables:
        hdr = None
        for i, row in enumerate(tb.rows):
            joined = "".join(build_text([c for c in ch if row.bbox[1] - 1 <= c[0] <= row.bbox[3] + 1]))
            if "项目编码" in joined or "项目名称" in joined:
                hdr = i
        if hdr is None:
            continue
        raw = []
        for row in tb.rows:
            for cc in row.cells:
                if cc:
                    raw += [cc[0], cc[2]]
        edges = dedupe(raw)
        if len(edges) < MINE[kind]:
            continue
        for ri in range(hdr + 1, tb.row_count):
            rb = tb.rows[ri].bbox
            sel = [c for c in ch if rb[1] - 1 <= c[0] <= rb[3] + 1]
            if sel:
                cells = cells_of(sel, edges)
                if any(cells):
                    rows.append({"kind": kind, "page": pno + 1, "unit": unit, "cells": cells})
    return rows


def main(pdf, out):
    d = pymupdf.open(pdf)
    n = d.page_count
    d.close()
    os.makedirs(out, exist_ok=True)
    nproc = max(1, min(8, os.cpu_count() or 4))
    res = []
    tasks = [(pdf, i) for i in range(n)]
    if nproc == 1:
        for t in tasks:
            res.extend(scan_page(t))
    else:
        with ProcessPoolExecutor(max_workers=nproc) as ex:
            for rows in ex.map(scan_page, tasks, chunksize=8):
                res.extend(rows)
    res.sort(key=lambda r: r["page"])
    it = [{"page": r["page"], "unit": r["unit"], "cells": r["cells"]} for r in res if r["kind"] == "分部分项"]
    ms = [{"page": r["page"], "unit": r["unit"], "cells": r["cells"]} for r in res if r["kind"] == "措施项目"]
    json.dump(it, open(os.path.join(out, "items2.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
    json.dump(ms, open(os.path.join(out, "measures.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
    print(f"{n} 页、{nproc} 进程并行：分部分项 {len(it)} 条、措施 {len(ms)} 条 → {out}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])
