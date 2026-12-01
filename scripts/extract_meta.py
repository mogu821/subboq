# -*- coding: utf-8 -*-
"""extract_meta.py —— 从报价书里自动读工程名称与合同总价

用法：
    python extract_meta.py <报价文件> <work_dir>

不用再写 probe_total.py 去翻："表-1 工程项目总造价表"底下的合计行、"投标报价汇总表"的
投标报价列，脚本自己找。结果写到 <work_dir>/meta.json：{"project_name":…, "total":…}
"""
import json
import os
import re
import sys

TOTAL_HINTS = ("工程项目总造价表", "建设项目总造价", "投标报价汇总表", "单位工程费汇总")
TOTAL_KEYS = ("合", "计", "总报价", "总造价", "投标报价")

# 项目级"费用汇总表"：常见于陕西/国标清单格式，只有明细行、没有"合计"行
DETAIL_HINTS = ("工程项目清单费用汇总表", "工程项目清单汇总表",
                "建设项目费用汇总表", "工程项目费用汇总表")
# 明细累加时要剔除的项：预留金、暂列金额不属于分包范围
SKIP_ITEM = ("预留金", "暂列金额")


def norm(v):
    return "" if v is None else str(v).replace("\u3000", " ").strip()


def num(s):
    s = re.sub(r"[^\d.\-]", "", str(s).replace(",", ""))
    try:
        return float(s)
    except ValueError:
        return None


def scan_pdf(path):
    """PDF 报价书：从「工程项目总造价表／投标报价汇总表」读项目名称与合计总价。"""
    import pymupdf
    doc = pymupdf.open(path)
    name, total, src_pg = "", None, 0
    for pno in range(len(doc)):
        t = doc[pno].get_text()
        if not any(h in t for h in ("总造价表", "投标报价汇总", "工程项目清单费用汇总")):
            continue
        if not name:
            m = re.search(r"(?:项目名称|工程名称)\s*[：:]\s*([^\n]+)", t)
            if m:
                name = m.group(1).strip()
        lines = [l.strip() for l in t.splitlines()]
        for i, l in enumerate(lines):
            if l.replace(" ", "") not in ("合计", "总计", "总报价"):
                continue
            for l2 in lines[i + 1:i + 9]:
                v = num(l2)
                if v and v > 1e5:
                    if total is None or v > total:
                        total, src_pg = v, pno + 1
                    break
    doc.close()
    if not name:
        name = os.path.splitext(os.path.basename(path))[0]
    return {"project_name": name, "total": total,
            "from_sheet": f"PDF 第 {src_pg} 页" if src_pg else ""}


def scan(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    names = list(wb.sheetnames)
    name, total, src_sheet = "", None, ""

    # 工程名称：优先封面/总说明里的「工程名称：xxx」
    for sn in names[:40]:
        if "封面" not in sn and "说明" not in sn and "表-1" not in sn and "汇总" not in sn:
            continue
        for r in wb[sn].iter_rows(values_only=True):
            for c in r:
                t = norm(c)
                if t.startswith("工程名称"):
                    v = re.split(r"[：:]", t, maxsplit=1)[-1]
                    v = re.split(r"\s{2,}|专业|标段", v)[0].strip(" :：")
                    if v and len(v) > 3:
                        name = v
                        break
            if name:
                break
        if name:
            break

    # 总价：在造价汇总表里找合计行 / 总报价行，取最大金额
    cands = []
    for sn in names:
        if not any(h in sn for h in TOTAL_HINTS):
            continue
        for r in wb[sn].iter_rows(values_only=True):
            cells = [norm(c) for c in r]
            joined = "".join(cells)
            if not joined:
                continue
            hit = ("合计" in joined) or ("总报价" in joined) or ("总造价" in joined)
            if not hit:
                continue
            for c in cells:
                v = num(c)
                if v and v > 1000:
                    cands.append((v, sn))
        if cands:
            break

    # 兜底：项目级"工程项目清单费用汇总表"往往没有"合计"行，只有
    # 「序号 | 项目名称 | 金额」明细，此时按明细累加，剔掉预留金/暂列金额
    if not cands:
        for sn in names:
            if not any(h in sn for h in DETAIL_HINTS):
                continue
            s = 0.0
            for r in wb[sn].iter_rows(values_only=True):
                cells = [norm(c) for c in r]
                if len(cells) < 3:
                    continue
                if not re.fullmatch(r"\d+", cells[0]):
                    continue
                nm = cells[1]
                if any(k in nm for k in SKIP_ITEM):
                    continue
                v = None
                for c in reversed(cells):
                    v = num(c)
                    if v:
                        break
                if v and v > 0:
                    s += v
            if s > 1e5:
                cands.append((round(s, 2), sn))
                break
    wb.close()

    if cands:
        total, src_sheet = max(cands)[0], max(cands)[1]
    if not name:
        name = os.path.splitext(os.path.basename(path))[0]

    # 汇总表里的合计常是"含税总价"；若最大值明显超过分部分项十倍以上，取次大
    return {"project_name": name, "total": total, "from_sheet": src_sheet}


def scan_pdf(path):
    """PDF 报价书：从「工程项目总造价表／投标报价汇总表」读项目名称与合计总价。"""
    import pymupdf
    doc = pymupdf.open(path)
    name, total, src_pg = "", None, 0
    for pno in range(len(doc)):
        try:
            t = doc[pno].get_text("text")
        except Exception:
            continue
        if not t:
            continue
        if not name:
            m = re.search(r"(?:项目名称|工程名称)\s*[：:]\s*([^\n]+)", t)
            if m and len(m.group(1).strip()) > 3:
                name = m.group(1).strip()
        if not any(h in t for h in ("总造价表", "投标报价汇总", "工程项目清单费用汇总", "工程造价汇总")):
            continue
        lines = [l.strip() for l in t.splitlines() if l.strip()]
        for i, l in enumerate(lines):
            if l.replace(" ", "") not in ("合计", "总计", "总报价", "投标报价合计"):
                continue
            for l2 in lines[i:i + 10]:
                v = num(l2)
                if v and v > 1e5:
                    if total is None or v > total:
                        total, src_pg = v, pno + 1
                    break
        if total:
            break
    doc.close()
    if not name:
        name = os.path.splitext(os.path.basename(path))[0]
    return {"project_name": name, "total": total,
            "from_sheet": f"PDF 第 {src_pg} 页" if src_pg else ""}


def main(src, work):
    if src.lower().endswith(".pdf"):
        meta = scan_pdf(src)
    else:
        meta = scan(src)
    os.makedirs(work, exist_ok=True)
    json.dump(meta, open(os.path.join(work, "meta.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=2)
    print(f"工程名称：{meta['project_name']}")
    print(f"合同总价：{meta['total']:,.2f}" if meta["total"] else "合同总价：没找到（可按清单原值出）")
    if meta["from_sheet"]:
        print(f"取自：{meta['from_sheet']}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])
