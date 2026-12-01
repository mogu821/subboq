# -*- coding: utf-8 -*-
"""pick_preset.py —— 按清单内容判断工程类型，生成该项目的 config.json

用法：
    python pick_preset.py <work_dir> [--base 已填好的config.json] [--type 类型] [--list]

类型：fangjian 房建 / ditie 地铁 / shizheng 市政道路 / qiaoliang 桥梁 /
      guanlang 管网管廊 / yuanlin 园林景观 / zhuangshi 公装装饰 /
      changfang 工业厂房 / anzhuang 机电安装 / tongyong 通用（一个单位工程一包）

判别看**金额占比**，不看条目数——房建项目里安装条目常常占八成，但金额只占两成，
按条数判必然判错。
"""
import argparse
import copy
import json
import os
import re
import sys
from collections import OrderedDict, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
PRESET_DIR = os.path.join(SKILL, "assets", "presets")
BASE_DEFAULT = os.path.join(SKILL, "assets", "config.example.json")


def load(p):
    return json.load(open(p, encoding="utf-8"))


def list_presets():
    out = [("fangjian", "房建（房屋建筑与装饰）")]
    if os.path.isdir(PRESET_DIR):
        for f in sorted(os.listdir(PRESET_DIR)):
            if f.endswith(".json"):
                p = load(os.path.join(PRESET_DIR, f))
                out.append((f[:-5], p.get("type_name", f)))
    out.append(("tongyong", "通用（一个单位工程一包）"))
    return out


def code_of(it):
    c = it.get("code")
    if c:
        return str(c).strip()
    cells = it.get("cells") or []
    return str(cells[1]).strip() if len(cells) > 1 else ""


def name_of(it):
    n = it.get("name")
    if n:
        return str(n)
    cells = it.get("cells") or []
    return str(cells[2]) if len(cells) > 2 else ""


def amt_of(it):
    if "amt" in it:
        v = it.get("amt")
    else:
        cells = it.get("cells") or []
        v = cells[7] if len(cells) > 7 else "0"
    s = str(v).replace(",", "").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


CODE_RE = re.compile(r"^\d{12}$|^\d{2}B\d{3,4}$|^[A-Z]{2,3}\d{3,5}$|^补\d{2,5}$")


def load_items(work):
    """优先用已清洗的 final.json，其次 items2.json 并滤掉表头/分部标题行。"""
    fp = os.path.join(work, "final.json")
    if os.path.exists(fp):
        d = load(fp)
        its = d.get("items") if isinstance(d, dict) else d
        if its:
            print(f"读 final.json：{len(its)} 条（已清洗）")
            return its
    ip = os.path.join(work, "items2.json")
    if not os.path.exists(ip):
        sys.exit("找不到 items2.json，先跑 extract_any.py。")
    raw = load(ip)
    its = [it for it in raw if CODE_RE.match(code_of(it))]
    print(f"读 items2.json：{len(raw)} 行，保留 {len(its)} 条有效清单")
    return its


def detect_type(items):
    """按金额占比判工程类型，返回 (类型, 章节占比, 依据)。"""
    total = sum(amt_of(it) for it in items) or 0.0
    by_ch = defaultdict(float)
    by_sub = defaultdict(float)
    by_cnt = defaultdict(int)
    for it in items:
        code = code_of(it)
        by_ch[code[:2]] += amt_of(it)
        by_sub[code[:4]] += amt_of(it)
        by_cnt[code[:2]] += 1

    if total > 0:
        share = {k: v / total for k, v in by_ch.items()}
        basis = "金额"
    else:
        n = len(items) or 1
        share = {k: v / n for k, v in by_cnt.items()}
        basis = "条数"

    s01 = share.get("01", 0)
    s03 = share.get("03", 0)
    s04 = share.get("04", 0)
    s05 = share.get("05", 0)
    s08 = share.get("08", 0)
    pct = {k: round(v, 2) for k, v in sorted(share.items()) if v > 0.005}

    if s04 >= 0.30:
        return "shizheng", pct, basis
    if s05 >= 0.30:
        return "yuanlin", pct, basis
    if s08 >= 0.30:
        return "ditie", pct, basis
    if s01 >= 0.10:
        zs = sum(by_sub.get(k, 0) for k in ("0111", "0112", "0113", "0114", "0115"))
        gk = by_sub.get("0106", 0) + by_sub.get("0107", 0)
        base01 = by_ch.get("01", 0) or 1
        if total > 0 and zs / base01 >= 0.60:
            return "zhuangshi", pct, basis
        if total > 0 and gk / base01 >= 0.50:
            return "changfang", pct, basis
        return "fangjian", pct, basis
    if s01 < 0.10 and s03 >= 0.60:
        return "anzhuang", pct, basis
    return "fangjian", pct, basis


def build_tongyong(items):
    """通用模式：一个单位工程一个包，任何类型都能出表。"""
    agg = OrderedDict()
    for it in items:
        u = (it.get("unit") or "未命名单位工程").strip()
        a = agg.setdefault(u, {"n": 0, "amt": 0.0})
        a["n"] += 1
        a["amt"] += amt_of(it)
    packs, rules = [], []
    for i, (u, a) in enumerate(agg.items(), 1):
        pid = f"{i:02d}"
        packs.append({"id": pid, "name": u, "type": "专业分包",
                      "sheet": f"{pid}{u[:12]}",
                      "content": u, "units": u,
                      "note": f"本标段对应清单中的「{u}」，共 {a['n']} 条；按清单项目特征整项报价，"
                              f"界面以本标段清单范围为准，与相邻标段交接面签约前书面确认。"})
        rules.append({"type": "unit_kw", "kw": [u], "pkg": pid})
    rules.append({"type": "default", "pkg": packs[0]["id"] if packs else "01"})
    cls = {"fallback": packs[0]["id"] if packs else "01",
           "unit_fix": {}, "rules": rules, "reclassify": [], "feat_clean": None}
    return packs, cls


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("work_dir")
    ap.add_argument("--base", default=None, help="已填好工程名/总价的 config，缺省用示例")
    ap.add_argument("--type", default=None)
    ap.add_argument("--list", action="store_true")
    a = ap.parse_args()

    if a.list:
        for k, v in list_presets():
            print(f"  {k:12s} {v}")
        return

    items = load_items(a.work_dir)
    if not items:
        sys.exit("清单一条都没解析出来，先检查 extract_any.py 的解析结果。")

    cfg = copy.deepcopy(load(a.base or BASE_DEFAULT))

    if a.type == "tongyong":
        packs, cls = build_tongyong(items)
        picked = "tongyong"
    elif a.type and a.type != "fangjian":
        p = load(os.path.join(PRESET_DIR, a.type + ".json"))
        packs, cls = p["packages"], p["classify"]
        picked = a.type
    elif a.type == "fangjian":
        packs, cls = cfg["packages"], cfg["classify"]
        picked = "fangjian"
    else:
        picked, pct, basis = detect_type(items)
        print(f"章节{basis}占比：{pct}")
        if picked == "fangjian":
            packs, cls = cfg["packages"], cfg["classify"]
        else:
            p = load(os.path.join(PRESET_DIR, picked + ".json"))
            packs, cls = p["packages"], p["classify"]

    cfg["packages"] = packs
    cfg["classify"] = cls
    out = os.path.join(a.work_dir, "config.json")
    json.dump(cfg, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    cnt = defaultdict(int)
    for it in items:
        code, unit, name = code_of(it), it.get("unit", "") or "", name_of(it)
        hit = None
        for r in cls["rules"]:
            t = r.get("type")
            if t == "unit_kw" and any(k in unit for k in r["kw"]):
                hit = r["pkg"]
                break
            if t == "code" and any(code.startswith(p) for p in r["prefix"]):
                if "kw" not in r or any(k in name for k in r["kw"]):
                    hit = r["pkg"]
                    break
            if t == "default":
                hit = r["pkg"]
                break
        cnt[hit or "?"] += 1

    print(f"工程类型：{picked}（{len(packs)} 个标段，清单 {len(items)} 条）")
    for p in packs:
        print(f"  {p['id']} {p['name'][:24]:26s} {cnt.get(p['id'], 0):5d} 条")
    print("已写出:", out)
    print("下一步：把 config.json 里的 project_name / total 改成真实值，再跑 "
          "prep_calc.py → prep_mat.py → build_workbook.py。")


if __name__ == "__main__":
    main()


