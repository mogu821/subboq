# -*- coding: utf-8 -*-
"""extract_any.py —— 任意格式的投标报价 → 清单表格（items2.json / measures.json）

支持的输入：
    .pdf          电子版报价（有文字层；扫描件不支持，需要先 OCR）
    .docx         Word 表格版清单
    .doc          老版 Word（借用本机 Word 另存为 docx 后再解析）
    .xlsx / .xlsm Excel / 广联达导出的清单表格
    .xls          老版 Excel（xlrd 读取）
    .csv / .txt   文本表格（逗号/制表符/竖线分隔）

用法：
    python extract_any.py <报价文件> <work_dir>
输出：
    <work_dir>/items2.json    分部分项行 [{page,unit,cells[8]}]
    <work_dir>/measures.json  措施项目行，结构同上
cells 固定 8 列顺序：序号/项目编码/项目名称/项目特征/计量单位/工程数量/综合单价/合价
"""
import csv
import json
import os
import re
import sys

CODE_RE = re.compile(r"^\d{12}$|^\d{2}B\d{3,4}$")
NUM_RE = re.compile(r"^-?[\d,]+(\.\d+)?$")

HEAD_KEYS = {"sn": ("序号",), "code": ("项目编码", "编码", "编号"),
             "name": ("项目名称", "名称"), "feat": ("项目特征", "特征描述", "特征"),
             "unit": ("计量单位", "单位"), "qty": ("工程数量", "工程量", "数量"),
             "up": ("综合单价", "单价"), "amt": ("合价", "金额", "合计金额")}

COLS8 = ["sn", "code", "name", "feat", "unit", "qty", "up", "amt"]


# ---------------- 通用工具 ----------------
def norm(v):
    if v is None:
        return ""
    s = str(v)
    s = s.replace("\u3000", " ").replace("\xa0", " ").replace("\x7f", "")
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


def is_num(s):
    return bool(NUM_RE.match(str(s).replace(" ", "")))


def find_header(grid, max_scan=30):
    """在前若干行里找表头：同一行含「编码/名称」类字段且非空单元格 ≥3。

    广联达的「工程名称：xxx  标段：xxx」抬头行也含「名称」二字，必须先排掉，
    否则表头行会错位到抬头行，后面一列都对不上。
    """
    for i, row in enumerate(grid[:max_scan]):
        cells = [norm(c) for c in row]
        joined = "".join(cells)
        if not joined:
            continue
        # 报表把表头写成「项 目 名 称」「计 量 单 位」是常态，比对前去空格
        squash = re.sub(r"\s+", "", joined)
        if re.match(r"^(工程名称|标段|金额单位|单位工程名称)", squash) and "编码" not in squash:
            continue
        has_code = any(k in squash for k in ("编码", "编号"))
        has_name = "名称" in squash
        filled = sum(1 for c in cells if c)
        if filled >= 3 and (has_code or has_name):
            return i
    return None


def map_cols(header):
    """表头文字 → 8 列下标。找不到的列留 None。"""
    m = {}
    cells = [re.sub(r"\s+", "", norm(c)) for c in header]
    for i, h in enumerate(cells):
        if not h:
            continue
        for key, kws in HEAD_KEYS.items():
            if key in m:
                continue
            if any(k == h or k in h for k in kws):
                # 「工程名称」不是项目名称列
                if key == "name" and "工程名称" in h:
                    continue
                m[key] = i
                break
    return m


def rows_from_grid(grid, hrow, cmap, unit, tag, start_sn=0):
    """表头以下逐行抽取，返回 [{page,unit,cells}]。"""
    out = []
    sn_auto = start_sn
    loose = tag == "meas" and "code" not in cmap  # 措施表通常没有编码列
    for row in grid[hrow + 1:]:
        vals = [norm(c) for c in row]
        if not any(vals):
            continue
        joined = "".join(vals)
        if re.match(r"^合\s*计", joined) or "本页小计" in joined or "合计：" in joined:
            continue
        cells = []
        for key in COLS8:
            idx = cmap.get(key)
            cells.append(vals[idx] if idx is not None and idx < len(vals) else "")
        # 没有编码列时，从名称里拆编码
        if not cells[1]:
            m = re.match(r"^(\d{12}|\d{2}B\d{3,4})\s*(.*)$", cells[2])
            if m:
                cells[1], cells[2] = m.group(1), m.group(2)
        # 广联达把项目特征塞在名称列里：「桩名\x7f\n[项目特征]\n1.桩径…」
        if "[项目特征]" in cells[2]:
            nm, ft = cells[2].split("[项目特征]", 1)
            cells[2] = nm.strip()
            if not cells[3]:
                cells[3] = ft.strip()
        code = cells[1].replace(" ", "")
        if loose:
            # 措施表：只收顶层编号行（2、3、4…），子项 2.1/2.2 与「一 通用项目」分组行
            # 的金额已含在顶层行里，收了就重复
            if not re.match(r"^\d+(\.0)?$", cells[0] or "") or not cells[7]:
                continue
            cells[1] = cells[1] or f"M{cells[0]}"
        elif not (CODE_RE.match(code) or re.match(r"^[A-Z]{2,3}\d{3,5}$", code)
                  or re.match(r"^补\d{2,5}$", code)):
            # 只认标准编码与补充清单编码；分部标题行、合计行一律不收
            continue
        cells[1] = cells[1] or code
        if not cells[0]:
            sn_auto += 1
            cells[0] = str(sn_auto)
        cells[7] = cells[7].replace(" ", "")
        cells[5] = cells[5].replace(" ", "")
        out.append({"page": 1, "unit": unit, "cells": cells, "tag": tag})
    return out


def guess_unit(grid, hrow, fallback=""):
    """表头以上找「工程名称：xxx」或「标段：xxx」作为单位工程名。"""
    for row in grid[:max(hrow, 1)]:
        for c in row:
            s = norm(c)
            if re.match(r"^工程名称\s*[：:]", s):
                v = re.split(r"[：:]", s, maxsplit=1)[-1]
                v = re.split(r"\s{2,}|标段|金额单位", v)[0]
                return v.strip(" :：")
    return fallback


def tag_of(text):
    t = norm(text)
    if "措施" in t:
        return "meas"
    return "item"


# ---------------- Excel ----------------
# 广联达/新点导出的报价书动辄几千张表（封面、汇总、分析表、材料表、设备表……），
# 真正要的只有「分部分项清单」和「措施项目清单」两种。逐张读会把一半时间花在
# 读无用的分析表上——5000 张表的报价书，筛完只剩几百张，快十倍。
EXCLUDE_KW = ("分析", "工料")


def unit_of_title(t):
    m = re.search(r"[【\[](.+?)[】\]]", t)
    return m.group(1).strip() if m else t.strip()


def pick_sheets(names):
    """每个单位工程只挑一张分部分项表、一张措施表。

    有「表-2」「表-3」标准表就只用标准表——同一份数据往往还排了「常用-3 项目特征
    单列」版，两份都读会让条数翻倍。
    """
    def ok(t, key):
        return key in t and not any(e in t for e in EXCLUDE_KW)

    out = []
    for pref, key in (("表-2", "分部分项"), ("表-3", "措施")):
        std = [t for t in names if t.startswith(pref) and ok(t, key)]
        if std:
            out += std
            continue
        seen = set()
        for t in names:
            if ok(t, key) and unit_of_title(t) not in seen:
                out.append(t)
                seen.add(unit_of_title(t))
    return out


def read_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    names = list(wb.sheetnames)
    pick = set(pick_sheets(names))
    book = []
    for ws in wb.worksheets:
        if pick and ws.title not in pick:
            continue
        book.append((ws.title, [list(r) for r in ws.iter_rows(values_only=True)]))
    if not book:  # 没有标准表名，退回全量流式读
        book = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)])
                for ws in wb.worksheets]
    wb.close()
    print(f"Excel 共 {len(names)} 张表，按清单表名筛出 {len(book)} 张来读")
    return book


def read_xls(path):
    import xlrd
    wb = xlrd.open_workbook(path, formatting_info=False)
    book = []
    for sh in wb.sheets():
        grid = [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
        for (r1, r2, c1, c2) in sh.merged_cells:
            v = sh.cell_value(r1, c1)
            for r in range(r1, r2):
                for c in range(c1, c2):
                    if r < len(grid) and c < len(grid[r]):
                        grid[r][c] = v
        book.append((sh.name, grid))
    return book


def extract_excel(path):
    book = read_xlsx(path) if path.lower().endswith((".xlsx", ".xlsm")) else read_xls(path)
    items, meas, notes = [], [], []
    for title, grid in book:
        hrow = find_header(grid)
        if hrow is None:
            notes.append(f"跳过无表头页：{title}")
            continue
        # 两行表头：第一行「金额（元）」，第二行「综合单价 / 合价」，拼起来才认得出列
        header = grid[hrow]
        if hrow + 1 < len(grid):
            header = [f"{norm(a)} {norm(b)}".strip()
                      for a, b in zip(header, grid[hrow + 1])]
        cmap = map_cols(header)
        if "code" not in cmap and "name" not in cmap:
            notes.append(f"跳过无编码列页：{title}")
            continue
        unit = unit_of_title(title)
        if unit == title:
            unit = guess_unit(grid, hrow, fallback=title)
        tag = tag_of(title + "".join(norm(c) for c in grid[max(hrow - 1, 0)]))
        rows = rows_from_grid(grid, hrow, cmap, unit, tag)
        (meas if tag == "meas" else items).extend(rows)
        notes.append(f"{title}: 表头第{hrow + 1}行，{len(rows)} 条，单位工程『{unit}』")
    return items, meas, notes


# ---------------- Word ----------------
def extract_docx(path):
    import docx
    if path.lower().endswith(".doc"):
        path = doc_to_docx(path)
    doc = docx.Document(path)
    items, meas, notes = [], [], []
    last_heading = ""
    body = doc.element.body
    unit_ctx = ""
    # python-docx 不保证表格与段落顺序，这里按文档顺序遍历
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    def iter_block(container):
        for child in container.iterchildren():
            if child.tag.endswith("}p"):
                yield Paragraph(child, container)
            elif child.tag.endswith("}tbl"):
                yield Table(child, container)

    for blk in iter_block(body):
        if isinstance(blk, Paragraph):
            t = norm(blk.text)
            if not t:
                continue
            if re.match(r"^工程名称\s*[：:]", t):
                unit_ctx = re.split(r"[：:]", t, maxsplit=1)[-1]
                unit_ctx = re.split(r"\s{2,}|标段|金额单位", unit_ctx)[0].strip(" :：")
            elif len(t) <= 40:
                last_heading = t
            continue
        # 表格
        grid = [[c.text for c in row.cells] for row in blk.rows]
        hrow = find_header(grid)
        if hrow is None:
            notes.append(f"跳过无表头表格（前文：{last_heading[:18]}）")
            continue
        cmap = map_cols(grid[hrow])
        if "code" not in cmap and "name" not in cmap:
            continue
        unit = unit_ctx or guess_unit(grid, hrow, fallback=last_heading)
        tag = tag_of(last_heading + "".join(norm(c) for c in grid[hrow]))
        rows = rows_from_grid(grid, hrow, cmap, unit, tag)
        (meas if tag == "meas" else items).extend(rows)
        notes.append(f"表格（前文：{last_heading[:18]}）：{len(rows)} 条")
    return items, meas, notes


def doc_to_docx(path):
    """老版 .doc：借本机 Word 另存为 docx。"""
    out = os.path.splitext(path)[0] + ".converted.docx"
    if os.path.exists(out):
        return out
    try:
        import win32com.client as win32
        app = win32.Dispatch("Word.Application")
        app.Visible = False
        app.DisplayAlerts = False
        d = app.Documents.Open(os.path.abspath(path), ReadOnly=True)
        d.SaveAs2(os.path.abspath(out), FileFormat=16)
        d.Close(False)
        app.Quit()
        print("已转换 .doc →", out)
        return out
    except Exception as e:
        raise SystemExit(f"无法解析 .doc（{e}）：请先用 Word 另存为 .docx 再运行。")


# ---------------- CSV / TXT ----------------
def extract_text_table(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "gbk", "utf-16"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise SystemExit("文本编码无法识别，请另存为 UTF-8 或 Excel。")
    lines = [l for l in text.splitlines() if l.strip()]
    if not lines:
        raise SystemExit("文件为空。")
    delim = max([",", "\t", "|", ";"], key=lambda d: lines[0].count(d))
    if lines[0].count(delim) == 0:
        delim = None
    grid = [next(csv.reader([l], delimiter=delim)) if delim else [l] for l in lines]
    hrow = find_header(grid)
    if hrow is None:
        raise SystemExit("没有识别到表头（需要含「项目编码/项目名称」的行）。")
    cmap = map_cols(grid[hrow])
    unit = guess_unit(grid, hrow)
    rows = rows_from_grid(grid, hrow, cmap, unit, "item")
    return rows, [], [f"文本表：{len(rows)} 条"]


# ---------------- PDF ----------------
def extract_pdf_file(path):
    """PDF 交给 extract_pdf.py：读页面矢量线拿列/行边界，多进程并行，428 页约 3 秒。
    早先在这里内嵌 find_tables 版本，一页两三秒，整份 70 秒还容易卡住，已废弃。"""
    import subprocess
    import tempfile
    here = os.path.dirname(os.path.abspath(__file__))
    tmp = tempfile.mkdtemp(prefix="subboq_pdf_")
    r = subprocess.run([sys.executable, os.path.join(here, "extract_pdf.py"), path, tmp],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (r.stdout or "").strip()
    if out:
        print(out)
    if r.returncode != 0:
        raise SystemExit("PDF 解析失败：\n" + ((r.stderr or out or "")[-1500:]))
    ip = os.path.join(tmp, "items2.json")
    mp = os.path.join(tmp, "measures.json")
    items = json.load(open(ip, encoding="utf-8")) if os.path.exists(ip) else []
    ms = json.load(open(mp, encoding="utf-8")) if os.path.exists(mp) else []
    for m in ms:
        m["tag"] = "meas"
    if not items:
        raise SystemExit("这个 PDF 没抽到清单行：可能是扫描件（没有文字层，需先 OCR），或表格里没有「项目编码／项目名称」列。")
    notes = [f"分部分项 {len(items)} 条", f"措施 {len(ms)} 条"]
    return items, ms, notes


# ---------------- 主流程 ----------------
def main(src, work_dir):
    ext = os.path.splitext(src)[1].lower()
    if ext == ".pdf":
        items, ms, notes = extract_pdf_file(src)
    elif ext in (".docx", ".doc"):
        items, ms, notes = extract_docx(src)
    elif ext in (".xlsx", ".xlsm", ".xls"):
        items, ms, notes = extract_excel(src)
    elif ext in (".csv", ".txt"):
        items, ms, notes = extract_text_table(src)
    else:
        raise SystemExit(f"不支持的文件类型 {ext}：支持 pdf / docx / doc / xlsx / xls / csv / txt。")

    os.makedirs(work_dir, exist_ok=True)
    for rows in (items, ms):
        for r in rows:
            r.pop("tag", None)
    json.dump(items, open(os.path.join(work_dir, "items2.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=0)
    json.dump(ms, open(os.path.join(work_dir, "measures.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=0)
    print("\n".join(notes))
    print(f"合计：分部分项 {len(items)} 条、措施 {len(ms)} 条 → {work_dir}")
    if not items:
        raise SystemExit("一条都没抽到：请确认表格里有「项目编码 / 项目名称」列，或改用原始报价文件。")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])
