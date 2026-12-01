# -*- coding: utf-8 -*-
"""清单清洗 + 标段归类 + 合同单价反算
用法: python prep_calc.py <work_dir> [config.json]
输入: <work_dir>/items2.json（extract_pdf.py 产出）、measures.json
输出: <work_dir>/final.json  {items:[...], pro:{单位工程:[专业措施]}, k, src, total}
"""
import json, os, re, sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

OUT = sys.argv[1] if len(sys.argv) > 1 else os.getcwd()
CFGP = sys.argv[2] if len(sys.argv) > 2 else os.path.join(OUT, "config.json")
CFG = json.load(open(CFGP, encoding="utf-8"))
CLS = CFG.get("classify", {})
TAXK = float(CFG.get("tax_factor", 1.09))
MEAS_PREFIX = CFG.get("meas_prefix", "011802")
TOTAL = Decimal(str(CFG["total"]))
MEAS_PKG = CFG.get("meas_pkg", "05")

rows = json.load(open(os.path.join(OUT, "items2.json"), encoding="utf-8"))
meas = json.load(open(os.path.join(OUT, "measures.json"), encoding="utf-8"))

# ---------- 1. 单元格 → 清单条目 ----------
CODE_RE = re.compile(r"^(\d{12}|\d{2}B\d{3}|\d{2}B\d{4})$")
UNIT_FIX = CLS.get("unit_fix", {})
items, skipped = [], []
for r in rows:
    for _a, _b in UNIT_FIX.items():
        r["unit"] = r["unit"].replace(_a, _b)
    c = r["cells"] + [""] * (8 - len(r["cells"]))
    sn, code, name, feat, u, qty, up, amt = c[:8]
    code = (code or "").strip()
    m = re.match(r"^(\d{12}|\d{2}B\d{3})\s*(.*)$", code)
    if m and not (name or "").strip():
        code, name = m.group(1), m.group(2)
    # 只收标准清单编码与补充清单编码；分部标题行、合计行一律跳过
    if not (re.match(r"^\d{12}$", code) or re.match(r"^\d{2}B\d{3,4}$", code)
            or re.match(r"^[A-Z]{2,3}\d{3,5}$", code) or re.match(r"^补\d{2,5}$", code)):
        skipped.append((r["page"], r["unit"], code, name))
        continue
    try:
        q = float((qty or "0").replace(",", "") or 0)
        a = float((amt or "0").replace(",", "") or 0)
    except ValueError:
        skipped.append((r["page"], r["unit"], code, name)); continue
    items.append(dict(page=r["page"], unit=r["unit"].strip(), sn=(sn or "").strip(),
                      code=code, name=(name or "").strip(), feat=feat or "",
                      unitm=(u or "").strip(), qty=q, qtyraw=(qty or "").strip(),
                      up=(up or "").strip(), amt=a))

# ---------- 2. 标段归类 ----------
def pkg_of(it):
    for r in CLS.get("rules", []):
        t = r.get("type")
        if t == "unit_kw":
            if any(k in it["unit"] for k in r["kw"]): return r["pkg"]
        elif t == "code":
            if any(it["code"].startswith(p) for p in r["prefix"]):
                if "kw" not in r or any(k in it["name"] for k in r["kw"]): return r["pkg"]
        elif t == "chapter_kw":
            if any(k in it.get("chapter", "") for k in r["kw"]): return r["pkg"]
        elif t == "default":
            return r["pkg"]
    return CLS.get("fallback", "05")

for it in items:
    it["pkg"] = pkg_of(it)

# ---------- 3. 界面重归类 ----------
for r in CLS.get("reclassify", []):
    for it in items:
        if it["pkg"] != r["pkg"]: continue
        ok = True
        if "code" in r: ok &= it["code"].startswith(r["code"])
        if "name_kw" in r: ok &= any(k in it["name"] for k in r["name_kw"])
        if "feat_kw" in r: ok &= all(k in it["feat"] for k in r["feat_kw"])
        if ok: it["pkg2"] = r["to"]
for it in items:
    it.setdefault("pkg2", it["pkg"])
for r in CLS.get("overrides", []):
    for it in items:
        if it["code"].startswith(r["code"]) and ("unit_kw" not in r or any(k in it["unit"] for k in r["unit_kw"])):
            it["pkg2"] = r["to"]

# ---------- 4. 项目特征清洗（如防水只留防水做法） ----------
CF = CLS.get("feat_clean")
def clean_feat(it):
    if not CF or it["pkg2"] != CF.get("pkg"): return it["feat"]
    if any(k in it["name"] for k in CF.get("name_except", [])): return it["feat"]
    lines = [l.strip() for l in it["feat"].split("\n") if l.strip()]
    keep = [l for l in lines if any(re.search(k, l) for k in CF["keep_kw"])]
    if not keep: return it["feat"]
    out = []
    for i, l in enumerate(keep, 1):
        t = re.sub(r"^\d+\s*[.、．]\s*", "", l)
        out.append((f"{i}." if not re.match(r"^\d", t) else f"（{i}）") + t)
    return "\n".join(out)

for it in items:
    it["feat2"] = clean_feat(it)

# ---------- 5. 专业措施项目 ----------
_pro = defaultdict(list)
for m in meas:
    c = m["cells"] + [""] * (8 - len(m["cells"]))
    code, name, amt = c[1], c[2], c[7]
    if not code or not code.startswith(MEAS_PREFIX): continue
    if "合" in (name or "") and "计" in (name or ""): continue
    try: v = float((amt or "0").replace(",", ""))
    except ValueError: continue
    if v <= 0: continue
    _pro[m["unit"]].append({"code": code, "name": name, "amt": v})
PRO = round(sum(x["amt"] for u in _pro for x in _pro[u]), 2)

# ---------- 6. 反算 k 与合同单价 ----------
SRC = Decimal(str(round(sum(it["amt"] for it in items), 2)))
if SRC == 0:
    # 纯招标清单（只有工程量、没有单价合价）：不做反算，k 记 1，rev 全部留空
    print("⚠ 清单里没有单价合价（纯招标清单·量版），跳过合同单价反算，只出工程量。")
    k = Decimal("1")
else:
    k = (TOTAL - Decimal(str(PRO * TAXK))) / SRC
print("条数", len(items), "分部分项合计", f"{SRC:,.2f}", "专业措施", f"{PRO:,.2f}", "k=", float(k))
for it in items:
    r = (Decimal(str(it["amt"])) * k).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    it["rev"] = float(r)
    it["price"] = it["rev"] / it["qty"] if it["qty"] else 0.0
for u in _pro:
    for x in _pro[u]:
        x["rev"] = round(x["amt"] * TAXK, 2)
plan = Decimal(str(round(sum(it["rev"] for it in items) + sum(x["rev"] for u in _pro for x in _pro[u]), 2)))
gap = TOTAL - plan
print("反算合计", f"{plan:,.2f}", "差额", gap)
if abs(gap) >= Decimal("0.01"):
    big = max(items, key=lambda x: x["rev"])
    big["rev"] = float(Decimal(str(big["rev"])) + gap)
    big["price"] = big["rev"] / big["qty"] if big["qty"] else 0.0
    print("尾差并入", big["name"], gap)

json.dump({"items": items, "pro": dict(_pro), "k": float(k), "src": float(SRC), "total": float(TOTAL)},
          open(os.path.join(OUT, "final.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=0)
agg = defaultdict(lambda: [0, 0.0])
for it in items:
    agg[it["pkg2"]][0] += 1; agg[it["pkg2"]][1] += it["rev"]
for u in _pro:
    for x in _pro[u]:
        agg[MEAS_PKG][0] += 1; agg[MEAS_PKG][1] += x["rev"]
for key in sorted(agg): print(" ", key, agg[key][0], f"{agg[key][1]:,.2f}")
print("SUM", f"{sum(v[1] for v in agg.values()):,.2f}", "跳过的行", len(skipped))



