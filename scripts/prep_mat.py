# -*- coding: utf-8 -*-
"""甲供材识别与扣除
用法: python prep_mat.py <work_dir> <人材机汇总.xls> [config.json]
输入: <work_dir>/final.json + 标段人材机汇总
输出: <work_dir>/mat.json  {items:[{.. mat 含税扣减, mat0 不含税列示, net 合同收入}], rate, M, ded}
"""
import json, os, sys, collections

W = sys.argv[1]
MATX = sys.argv[2]
CFGP = sys.argv[3] if len(sys.argv) > 3 else os.path.join(W, "config.json")
CFG = json.load(open(CFGP, encoding="utf-8"))
TAXK = float(CFG.get("tax_factor", 1.09))
MT = CFG.get("materials", {})
d = json.load(open(os.path.join(W, "final.json"), encoding="utf-8"))
items = d["items"]
for it in items:
    it["qty"] = float(it["qty"])

# 末位标段并入（如"其他零星"拆并到主体/二次结构）
for it in items:
    for r in CFG.get("merge_pkg", []):
        if it["pkg2"] == r["from"]:
            it["pkg2"] = r["to"] if any(k in it["name"] for k in r.get("name_kw", [r.get("to")])) else r.get("else", r["to"])

try:
    import xlrd
    sh = xlrd.open_workbook(MATX).sheet_by_index(0)
    rows = []
    for r in range(1, sh.nrows):
        v = [sh.cell_value(r, c) for c in range(sh.ncols)]
        if len(v) > 3 and v[3]: rows.append(v)
except Exception:
    import openpyxl
    sh = openpyxl.load_workbook(MATX, data_only=True).worksheets[0]
    rows = []
    for r in sh.iter_rows(min_row=2, values_only=True):
        v = list(r) + [None] * 9
        if v[3]: rows.append(v)

# 人材机表结构：0编码 1类别 2名称 3规格型号 4单位 5数量 6市场价 7(空) 8市场价合计
NCOL_NAME, NCOL_SPEC, NCOL_AMT = int(CFG.get("mat_cols", {}).get("name", 2)), int(CFG.get("mat_cols", {}).get("spec", 3)), int(CFG.get("mat_cols", {}).get("amount", 8))

def cell(v, i):
    return str(v[i]) if len(v) > i and v[i] is not None else ""

def S(mat_cfg):
    tot = 0.0
    for v in rows:
        txt = cell(v, 1) + "|" + cell(v, NCOL_NAME) + "|" + cell(v, NCOL_SPEC)
        if any(k in txt for k in mat_cfg["match"]):
            try: tot += float(v[NCOL_AMT] or 0)
            except (TypeError, ValueError): pass
    return tot

M = {k: S(c) for k, c in MT.items()}

def sel(pkg, pick):
    out = [it for it in items if it["pkg2"] == pkg]
    if "unit" in pick: out = [it for it in out if it["unitm"] == pick["unit"]]
    if "name_kw" in pick: out = [it for it in out if any(k in it["name"] for k in pick["name_kw"])]
    if "name_not" in pick: out = [it for it in out if not any(k in it["name"] for k in pick["name_not"])]
    return out

def split(total, parts):
    s = sum(parts.values())
    return {k: total * v / s for k, v in parts.items()} if s else {}

ded = collections.defaultdict(float)
for key, rules in CFG.get("alloc", {}).items():
    for r in rules:
        if r.get("pkg"):                       # 固定归某个标段
            ded[r["pkg"]] += M.get(key, 0.0)
        else:                                  # 按清单量/额占比分摊
            parts = {}
            for p in r["parts"]:
                sub = sel(p["pkg"], p.get("pick", {}))
                parts[p["pkg"]] = sum(it["qty"] if p.get("by", "qty") == "qty" else it["amt"] for it in sub)
            for k, v in split(M.get(key, 0.0), parts).items():
                ded[k] += v

rev = collections.defaultdict(float)
for it in items:
    rev[it["pkg2"]] += it["rev"]

rate = {k: (ded[k] * TAXK / rev[k] if rev[k] else 0.0) for k in rev}
for it in items:
    it["mat"] = round(it["rev"] * rate[it["pkg2"]], 2)
    it["net"] = round(it["rev"] - it["mat"], 2)

for k in sorted(rev):                          # 含税尾差归入各标段最大条目
    target = round(ded.get(k, 0.0) * TAXK, 2)
    got = round(sum(it["mat"] for it in items if it["pkg2"] == k), 2)
    diff = round(target - got, 2)
    if abs(diff) >= 0.005:
        big = max([it for it in items if it["pkg2"] == k], key=lambda it: it["rev"])
        big["mat"] = round(big["mat"] + diff, 2)
        big["net"] = round(big["rev"] - big["mat"], 2)

for it in items:                               # 不含税列示
    it["mat0"] = round(it["mat"] / TAXK, 2)
for k in sorted(rev):
    target = round(ded.get(k, 0.0), 2)
    got = round(sum(it["mat0"] for it in items if it["pkg2"] == k), 2)
    diff = round(target - got, 2)
    if abs(diff) >= 0.005:
        big = max([it for it in items if it["pkg2"] == k], key=lambda it: it["rev"])
        big["mat0"] = round(big["mat0"] + diff, 2)

json.dump({"items": items, "rate": rate, "M": M, "ded": dict(ded), "pro": d["pro"], "k": d["k"]},
          open(os.path.join(W, "mat.json"), "w", encoding="utf-8"), ensure_ascii=False)

print("甲供材（不含税，元）：")
for k, v in M.items(): print("  %-8s %16.2f" % (k, v))
print("  合计 %.2f" % sum(M.values()))
print("%-4s %14s %14s %14s %7s" % ("标段", "原收入(含税)", "甲供材", "净收入", "扣减率"))
tn = tm = tr = 0
for k in sorted(rev):
    sm = sum(it["mat"] for it in items if it["pkg2"] == k)
    sn = sum(it["net"] for it in items if it["pkg2"] == k)
    tn += sn; tm += sm; tr += rev[k]
    print("%-4s %14.2f %14.2f %14.2f %6.1f%%" % (k, rev[k], sm, sn, 100 * sm / rev[k] if rev[k] else 0))
print("%-4s %14.2f %14.2f %14.2f" % ("合计", tr, tm, tn))
print("净收入+甲供材 = %.2f（应为 %.2f）" % (tn + tm, tr))

