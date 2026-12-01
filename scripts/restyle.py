# -*- coding: utf-8 -*-
"""restyle.py —— 把清单 xlsx 的版面刷成「分包清单匠」标准版式

样式参数取自本项目定稿表实测值（古城项目 11 标段版），一字未改：
  明细页  标题16b/行高36；说明9号/行高30；表头9.5b/行高32/上下中粗线；
          分组行9.5b/行高24；数据行9号；合计行11b/行高26/上下中粗线；脚注8.5号/行高78
  汇总页  标题16b/行高38；表头10b/行高30；数据行10号/行高30起
  封面    20号工程名｜26号加粗标题｜16号副标题｜11号信息栏
  说明页  18b 标题/行高40；章节11b/行高29；正文11号
  页面    A3 横向、fitToWidth=1、前N行重复标题、冻结首行下方、页脚「第 &P 页 共 &N 页」

只改样式：不动数值、不动合并、不动列序、不动列宽、不填任何空白格。
"""
import math
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

FONT = "宋体"
THIN = Side(style="thin", color="000000")
MED = Side(style="medium", color="000000")

B_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_HEAD = Border(left=THIN, right=THIN, top=MED, bottom=MED)
B_TOTAL = Border(left=THIN, right=THIN, top=MED, bottom=MED)

HEAD_KEYS = ("序号", "序 号", "标段", "标段编号", "单体", "单位工程")


def f(size, bold=False):
    return Font(name=FONT, size=size, bold=bold)


def cjk_len(text):
    return sum(2 if ord(ch) > 127 else 1 for ch in str(text))


def wrap_rows(text, col_width):
    """估算在给定列宽下需要几行（列宽单位≈1个半角字符）。"""
    if text is None or str(text) == "":
        return 1
    n = cjk_len(text)
    return max(1, math.ceil(n / max(col_width, 4)))


def find_header_row(ws, limit=8):
    for r in range(1, min(limit, ws.max_row) + 1):
        for c in range(1, min(ws.max_column, 4) + 1):
            v = ws.cell(r, c).value
            if not isinstance(v, str):
                continue
            if v.strip() in HEAD_KEYS:
                filled = sum(1 for cc in range(1, ws.max_column + 1)
                             if isinstance(ws.cell(r, cc).value, str) and ws.cell(r, cc).value.strip())
                if filled >= 3:
                    return r
    return None


def col_align(ws, hrow):
    """按表头文字给定对齐方式与数字格式。"""
    spec = {}
    for c in range(1, ws.max_column + 1):
        h = ws.cell(hrow, c).value
        h = str(h).strip() if h is not None else ""
        if "序号" in h or "编号" in h or "单位" in h:
            spec[c] = ("center", None, "center")
        elif "数量" in h:
            spec[c] = ("right", "#,##0.###", "center")
        elif "占比" in h or "占" in h or "率" in h:
            spec[c] = ("center", "0.00%", "center")
        elif any(k in h for k in ("单价", "合价", "收入", "金额", "价值")):
            spec[c] = ("right", "#,##0.00", "center")
        elif "特征" in h or "工作内容" in h or "界面" in h:
            spec[c] = ("left", None, "top")
        else:
            spec[c] = ("left", None, "center")
    return spec


def page_setup(ws, hrow, paper=8):
    ws.freeze_panes = "A%d" % (hrow + 1)
    ws.print_title_rows = "1:%d" % hrow
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = paper
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.3, right=0.25, top=0.45, bottom=0.45,
                                  header=0.2, footer=0.2)
    ws.oddFooter.center.text = "第 &P 页 共 &N 页"
    ws.oddFooter.center.size = 9
    ws.oddFooter.center.font = FONT
    ws.sheet_view.showGridLines = False


def is_merged_span(ws, r):
    return any(m.min_row == r and m.max_col - m.min_col >= 2 for m in ws.merged_cells.ranges)


def style_detail(ws, hrow):
    ncol = ws.max_column
    widths = {c: (ws.column_dimensions[get_column_letter(c)].width or 10.0) for c in range(1, ncol + 1)}

    # 标题（表头以上第 1 行）
    r1 = 1
    c = ws.cell(r1, 1)
    c.font = f(16, True)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r1].height = 36

    # 说明行（表头以上其余行）
    for r in range(2, hrow):
        c = ws.cell(r, 1)
        c.font = f(9)
        c.alignment = Alignment(horizontal="left", vertical="center",
                                wrap_text=True, indent=1)
        ws.row_dimensions[r].height = 30

    # 表头
    for c in range(1, ncol + 1):
        cell = ws.cell(hrow, c)
        cell.font = f(9.5, True)
        cell.border = B_HEAD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hrow].height = 32

    spec = col_align(ws, hrow)
    total_done = False

    for r in range(hrow + 1, ws.max_row + 1):
        first = str(ws.cell(r, 1).value or "")
        span = is_merged_span(ws, r)
        is_total = span and "合计" in first
        is_group = span and not is_total

        if is_total:
            for c in range(1, ncol + 1):
                cell = ws.cell(r, c)
                cell.font = f(11, True)
                cell.border = B_TOTAL
                cell.alignment = Alignment(horizontal="right" if c in (1, 2) else "center",
                                           vertical="center")
            ws.row_dimensions[r].height = 26
            total_done = True
            continue

        if is_group:
            for c in range(1, ncol + 1):
                cell = ws.cell(r, c)
                cell.font = f(9.5, True)
                cell.border = B_ALL
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws.row_dimensions[r].height = 24
            continue

        rows_need = 1
        for c in range(1, ncol + 1):
            cell = ws.cell(r, c)
            cell.border = B_ALL
            cell.font = f(9)
            h_align, fmt, v_align = spec.get(c, ("left", None, "center"))
            wrap = h_align == "left"
            cell.alignment = Alignment(horizontal=h_align, vertical=v_align, wrap_text=wrap)
            if fmt:
                cell.number_format = fmt
            if wrap:
                rows_need = max(rows_need, wrap_rows(cell.value, widths[c]))
        ws.row_dimensions[r].height = min(90, max(24, round(12 * rows_need + 19.2, 1)))

    # 表尾脚注（合计行之后、跨列合并的长文本）
    if total_done:
        for r in range(hrow + 1, ws.max_row + 1):
            if r <= hrow:
                continue
            if ws.row_dimensions[r].height == 26:
                continue
        # 脚注行：最后一行且合并跨列、字号需 8.5
    for r in range(ws.max_row, hrow, -1):
        if is_merged_span(ws, r) and "注" in str(ws.cell(r, 1).value or ""):
            c = ws.cell(r, 1)
            c.font = f(8.5)
            c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
            ws.row_dimensions[r].height = 78
            break

    page_setup(ws, hrow)


def style_grid(ws, hrow, head_size=10, body_size=10):
    """汇总类表格：无分组行，整表细线框。"""
    ncol = ws.max_column
    widths = {c: (ws.column_dimensions[get_column_letter(c)].width or 10.0) for c in range(1, ncol + 1)}

    for r in range(1, hrow):
        c = ws.cell(r, 1)
        if r == 1:
            c.font = f(16, True)
            c.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[r].height = 38
        else:
            c.font = f(10)
            c.alignment = Alignment(horizontal="left", vertical="center")
            if ws.row_dimensions[r].height is None:
                ws.row_dimensions[r].height = 15

    for c in range(1, ncol + 1):
        cell = ws.cell(hrow, c)
        cell.font = f(head_size, True)
        cell.border = B_HEAD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hrow].height = 30

    spec = col_align(ws, hrow)
    for r in range(hrow + 1, ws.max_row + 1):
        if any(m.min_row == r and m.max_col - m.min_col >= 1 for m in ws.merged_cells.ranges):
            continue
        rows_need = 1
        for c in range(1, ncol + 1):
            cell = ws.cell(r, c)
            cell.border = B_ALL
            cell.font = f(body_size)
            h_align, fmt, v_align = spec.get(c, ("left", None, "center"))
            wrap = h_align == "left"
            cell.alignment = Alignment(horizontal=h_align, vertical=v_align, wrap_text=wrap)
            if fmt:
                cell.number_format = fmt
            if wrap:
                rows_need = max(rows_need, wrap_rows(cell.value, widths[c]))
        ws.row_dimensions[r].height = min(60, max(30, round(12 * rows_need + 18, 1)))

    page_setup(ws, hrow, paper=8)


def style_cover(ws):
    seq = 0
    for r in range(1, ws.max_row + 1):
        line_has = any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1))
        if not line_has:
            continue
        seq += 1
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.value in (None, ""):
                continue
            if seq == 1:
                cell.font = f(20)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif seq == 2:
                cell.font = f(26, True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif seq == 3:
                cell.font = f(16)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = f(11, bold=(c == 1))
                cell.alignment = Alignment(horizontal="center" if c == 1 else "left",
                                           vertical="center", wrap_text=True)
    ws.sheet_view.showGridLines = False


def style_note(ws):
    for r in range(1, ws.max_row + 1):
        row_merged = is_merged_span(ws, r)
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.value in (None, ""):
                continue
            txt = str(cell.value)
            # 编号列（1.1 / 2.3 这类），列窄，必须居中且不许折行
            if c == 1 and not row_merged and re.match(r"^[\d.]+$", txt.strip()):
                cell.font = f(11)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
                continue
            if r == 1 and len(txt) < 20:
                cell.font = f(18, True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                ws.row_dimensions[r].height = 40
            elif re.match(r"^[一二三四五六七八九十]+、", txt):
                cell.font = f(11, True)
                cell.alignment = Alignment(horizontal="left", vertical="center",
                                           wrap_text=True, indent=1)
                ws.row_dimensions[r].height = 29
            else:
                cell.font = f(11)
                cell.alignment = Alignment(horizontal="left", vertical="center",
                                           wrap_text=True, indent=1 if c > 1 else 0)
    ws.sheet_view.showGridLines = False


def style_plain(ws):
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.value in (None, ""):
                continue
            cell.font = f(11)
    ws.sheet_view.showGridLines = False


def main(src, dst=None):
    dst = dst or src.replace(".xlsx", "-版面重排.xlsx")
    wb = openpyxl.load_workbook(src)
    for ws in wb.worksheets:
        hrow = find_header_row(ws)
        t = ws.title
        if t == "封面":
            style_cover(ws)
        elif t == "编制说明":
            style_note(ws)
        elif hrow:
            if t.startswith("附表") or "汇总" in t or "划分" in t:
                style_grid(ws, hrow)
            else:
                style_detail(ws, hrow)
        else:
            style_plain(ws)
        print("styled:", t, "header=%s" % hrow)
    wb.save(dst)
    print("saved:", dst)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
