# -*- coding: utf-8 -*-
"""extract_mat.py —— 从报价书里自动抽人材机汇总，合成 prep_mat 能直接吃的一张表

用法：
    python extract_mat.py <报价文件> <work_dir>

报价书里常带几百张「常用-8 单位工程人材机汇总表【某单位工程】」，每张列名一样。
脚本按列名认列（名称及规格/单位/数量/市场价/市场价合计），拆出「人工/材料/机械」类别，
按 名称+单位 合并几百个单位工程，输出 <work_dir>/人材机汇总.xlsx，列序与广联达
「标段人材机汇总」一致，直接喂 prep_mat.py。

不用再自己写 probe_mat.py / merge_mat.py。
"""
import json
import os
import re
import sys
from collections import defaultdict


def norm(v):
    return "" if v is None else str(v).replace("\u3000", " ").strip()


def to_f(s):
    s = norm(s).replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def pick_sheets(names):
    out = [n for n in names if "人材机汇总" in n]
    if not out:
        out = [n for n in names if "人材机" in n and "分析" not in n]
    return out


def main(src, work):
    if not src.lower().endswith((".xlsx", ".xlsm", ".xls")):
        print("非 Excel 输入（PDF/Word/CSV 里不带人材机汇总表），甲供材两列留空。")
        return
    import openpyxl
    wb = openpyxl.load_workbook(src, data_only=True, read_only=True)
    sheets = pick_sheets(wb.sheetnames)
    if not sheets:
        print("这份文件里没有人材机汇总表，甲供材两列留空。")
        wb.close()
        return
    agg = defaultdict(lambda: [0.0, 0.0, 0.0])   # (类别,名称,单位) -> [数量,市场价(加权和),金额]
    nrow = 0
    for sn in sheets:
        cat = "材料"
        has_hdr = False
        cols = None
        for r in wb[sn].iter_rows(values_only=True):
            v = [norm(c) for c in r]
            if not any(v):
                continue
            joined = "".join(v)
            if not has_hdr:
                if ("名称" in joined) and ("数量" in joined):
                    has_hdr = True
                    # 按列名定位，别按位置硬套
                    def idx(kw, default):
                        for i, c in enumerate(v):
                            if kw in c:
                                return i
                        return default
                    cols = {"name": idx("名称", 1), "unit": idx("单位", 2),
                            "qty": idx("数量", 3), "amt": len(v) - 1}
                continue
            a0 = v[0] if v else ""
            if re.match(r"^[一二三四五六七八九十]+$", a0):
                t = "".join(v[1:3])
                if "人工" in t:
                    cat = "人工"
                elif "机械" in t or "台班" in t:
                    cat = "机械"
                else:
                    cat = "材料"
                continue
            if not re.match(r"^\d+$", a0):
                continue
            name = v[cols["name"]] if cols["name"] < len(v) else ""
            unit = v[cols["unit"]] if cols["unit"] < len(v) else ""
            qty = to_f(v[cols["qty"]]) if cols["qty"] < len(v) else 0.0
            amt = to_f(v[cols["amt"]]) if cols["amt"] < len(v) else 0.0
            if not name or not amt:
                continue
            k = (cat, name, unit)
            agg[k][0] += qty
            agg[k][1] += amt
            agg[k][2] += amt
            nrow += 1
    wb.close()

    from openpyxl import Workbook
    out = os.path.join(work, "人材机汇总.xlsx")
    wb2 = Workbook()
    ws = wb2.active
    ws.title = "人材机汇总"
    ws.append(["编码", "类别", "名称及规格", "规格型号", "单位", "数量", "市场价", "", "市场价合计"])
    for (cat, name, unit), (qty, amt, _) in sorted(agg.items(), key=lambda x: -x[1][2]):
        price = round(amt / qty, 4) if qty else 0.0
        # prep_mat 要求第4列(规格)非空，用它兜住
        ws.append(["", cat, name, name, unit, round(qty, 4), price, None, round(amt, 2)])
    wb2.save(out)
    print(f"从 {len(sheets)} 张人材机表合并 {nrow} 行 → {len(agg)} 种材料 → {out}")
    print(f"人工 {sum(1 for k in agg if k[0]=='人工')} 种、材料 {sum(1 for k in agg if k[0]=='材料')} 种、机械 {sum(1 for k in agg if k[0]=='机械')} 种")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])
