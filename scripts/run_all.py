# -*- coding: utf-8 -*-
"""run_all.py —— 一条命令跑完全流程，省掉一步步试错

用法：
    python run_all.py <报价文件> [选项]

    --work DIR        中间文件目录（默认 %TEMP%/subboq_run）
    --type 类型       强制工程类型（fangjian/ditie/shizheng/...，默认自动判）
    --total 金额      合同总价（不给就取 config 里的值；纯量版可不管）
    --name 工程名     工程名称
    --mat 人材机.xls  人材机汇总表（给了才扣甲供材）
    --reclass         强制按项目名称重判标段（自编号报价用）
    --out DIR         成品输出目录（默认当前目录）
    --pdf             成品再导一份 PDF（需本机装 Excel）

示例：
    python run_all.py 投标报价.xlsx --out ./out
    python run_all.py 投标报价.pdf --total 100000000 --name 示例项目 --out ./out
"""
import argparse
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)


def run(title, args, log_lines):
    t0 = time.time()
    p = subprocess.run([sys.executable] + args, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    dt = time.time() - t0
    out = (p.stdout or "") + (p.stderr or "")
    tail = [l for l in out.strip().splitlines() if l.strip()][-3:]
    log_lines.append((title, dt, p.returncode, tail))
    print(f"[{dt:6.1f}s] {title}")
    for l in tail:
        print("        " + l[:120])
    return p.returncode, out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--work", default=os.path.join(os.environ.get("TEMP", "."), "subboq_run"))
    ap.add_argument("--type", default=None)
    ap.add_argument("--total", type=float, default=None)
    ap.add_argument("--name", default=None)
    ap.add_argument("--mat", default=None)
    ap.add_argument("--reclass", action="store_true")
    ap.add_argument("--out", default=os.getcwd())
    ap.add_argument("--pdf", action="store_true")
    a = ap.parse_args()

    W = os.path.abspath(a.work)
    os.makedirs(W, exist_ok=True)
    # 清掉上一次的中间产物：工作目录是固定的，不清理就会把上一个项目的清单、
    # 甲供材汇总带进这一次（表现为甲供材金额等于上一个项目的数，净收入变成负数）
    for _f in ("items2.json", "measures.json", "meta.json", "config.json",
               "final.json", "mat.json", "人材机汇总.xlsx", "人材机汇总.xls"):
        _p = os.path.join(W, _f)
        if os.path.exists(_p):
            try:
                os.remove(_p)
            except OSError:
                pass
    logs = []
    t_all = time.time()

    # 0 依赖自检：缺 openpyxl 直接给安装命令，别跑到出表才崩
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        sys.exit("缺 openpyxl，先跑：python scripts/check_env.py --install")

    # 0.5 清掉上一个项目留在同一 work 目录的工程名/总价/成品名，免得张冠李戴
    _cp = os.path.join(W, "config.json")
    if os.path.exists(_cp):
        try:
            _old = json.load(open(_cp, encoding="utf-8"))
            for _k in ("project_name", "total", "out_name", "no_price", "cover"):
                _old.pop(_k, None)
            json.dump(_old, open(_cp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
        except Exception:
            os.remove(_cp)

    # 1 解析
    rc, _ = run("解析报价", [os.path.join(HERE, "extract_any.py"), a.src, W], logs)
    if rc:
        sys.exit("解析失败，先看上面的报错。")

    # 2 判工程类型 → config
    args = [os.path.join(HERE, "pick_preset.py"), W]
    if a.type:
        args += ["--type", a.type]
    run("判工程类型", args, logs)

    cfgp = os.path.join(W, "config.json")
    cfg = json.load(open(cfgp, encoding="utf-8"))
    if a.name:
        cfg["project_name"] = a.name
    cfg["out_dir"] = os.path.abspath(a.out)
    os.makedirs(cfg["out_dir"], exist_ok=True)
    if a.total:
        cfg["total"] = a.total

    # 2.5 自动读工程名与合同总价（省掉 probe_total.py 一遍遍翻表）
    if not a.name or not a.total:
        run("读工程名与总价", [os.path.join(HERE, "extract_meta.py"), a.src, W], logs)
        mp = os.path.join(W, "meta.json")
        if os.path.exists(mp):
            meta = json.load(open(mp, encoding="utf-8"))
            if not a.name and meta.get("project_name"):
                cfg["project_name"] = meta["project_name"]
            if not a.total and meta.get("total"):
                cfg["total"] = meta["total"]
            json.dump(cfg, open(cfgp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    # 没给合同总价时，按清单报价原值出（k=1，不放大），避免用示例总价瞎缩放出天价单价
    if not cfg.get("total"):
        _it0 = json.load(open(os.path.join(W, "items2.json"), encoding="utf-8"))
        _s = 0.0
        for it in _it0:
            try:
                _s += float(str((it.get("cells") or [""] * 8)[7]).replace(",", "") or 0)
            except ValueError:
                pass
        if _s > 0:
            cfg["total"] = round(_s, 2)
            print(f"[   -  ] 没读到合同总价，按清单报价原值 {_s:,.2f} 出表（不放大）")
        else:
            cfg["total"] = 0
        json.dump(cfg, open(cfgp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    stem = os.path.splitext(os.path.basename(a.src))[0]
    cfg["out_name"] = f"{cfg.get('project_name') or stem}-分包招标工程量清单.xlsx"
    json.dump(cfg, open(cfgp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    # 3 反算
    # 先看是不是纯招标清单（只有工程量）：合价非空的比例低于一成，就按量版处理，不做反算
    _items = json.load(open(os.path.join(W, "items2.json"), encoding="utf-8"))

    def _cell(it, i):
        cs = it.get("cells") or []
        return str(cs[i]).strip() if i < len(cs) else ""

    _filled = sum(1 for it in _items if _cell(it, 7) not in ("", "0", "0.0"))
    if _items and _filled < max(1, len(_items) * 0.1):
        cfg["no_price"] = True
        cfg["total"] = 0
        json.dump(cfg, open(cfgp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
        print(f"[   -  ] 只有 {_filled}/{len(_items)} 条带合价，按纯招标清单（量版）处理，只出工程量")
    rc, out3 = run("反算合同单价", [os.path.join(HERE, "prep_calc.py"), W, cfgp], logs)
    noprice = "纯招标清单" in out3 or bool(cfg.get("no_price"))
    if noprice and not cfg.get("no_price"):
        cfg["no_price"] = True
        cfg["total"] = 0
        json.dump(cfg, open(cfgp, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

    # 4 自编号报价 → 按名称重判
    fj = json.load(open(os.path.join(W, "final.json"), encoding="utf-8"))
    pkg_cnt = {}
    for it in fj["items"]:
        p = it.get("pkg2", "")
        pkg_cnt[p] = pkg_cnt.get(p, 0) + 1
    need = a.reclass or (pkg_cnt.get("07", 0) == 0 and pkg_cnt.get("09", 0) == 0
                         and len(fj["items"]) > 300)
    if need:
        if not a.reclass:
            print("        （07 外墙与 09 装饰都是 0 条，像是自编号报价，自动按名称重判）")
        run("按名称重判标段", [os.path.join(HERE, "reclass_by_name.py"), W, cfgp], logs)

    # 5 甲供材：没给人材机表就从报价书里自己抽（省掉 probe_mat.py / merge_mat.py）
    matf = a.mat
    if not matf:
        rc_m, out_m = run("抽人材机汇总", [os.path.join(HERE, "extract_mat.py"), a.src, W], logs)
        cand = os.path.join(W, "人材机汇总.xlsx")
        if os.path.exists(cand):
            matf = cand
    if matf:
        run("扣甲供材", [os.path.join(HERE, "prep_mat.py"), W, matf, cfgp], logs)
    else:
        fj = json.load(open(os.path.join(W, "final.json"), encoding="utf-8"))
        for it in fj["items"]:
            it["mat"] = 0.0
            it["mat0"] = 0.0
            it["net"] = it.get("rev", 0.0)
        json.dump({"items": fj["items"], "pro": fj["pro"], "k": fj["k"], "rate": 0.0},
                  open(os.path.join(W, "mat.json"), "w", encoding="utf-8"),
                  ensure_ascii=False, indent=0)
        print("[   -  ] 文件里没有人材机汇总表，甲供材两列留空")

    # 6 出表
    rc, _ = run("生成工作簿", [os.path.join(HERE, "build_workbook.py"), W, cfgp], logs)
    if rc:
        sys.exit("出表失败，看上面的报错。")
    xlsx = os.path.join(cfg["out_dir"], cfg["out_name"])

    # 7 刷标准版式（A3 横向、前四行重复标题、页脚页码、零填充黑白线框）
    if os.path.exists(xlsx):
        rc, _ = run("刷标准版式", [os.path.join(HERE, "restyle.py"), xlsx, xlsx], logs)

    # 8 可选导 PDF
    if a.pdf and os.path.exists(xlsx):
        t0 = time.time()
        try:
            import win32com.client as win32
            app = win32.Dispatch("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            wb = app.Workbooks.Open(os.path.abspath(xlsx))
            wb.ExportAsFixedFormat(0, os.path.abspath(os.path.splitext(xlsx)[0] + ".pdf"))
            wb.Close(False)
            app.Quit()
            print(f"[{time.time()-t0:6.1f}s] 导出 PDF")
        except Exception as e:
            print(f"[   -  ] 导 PDF 失败：{e}")

    print("\n" + "=" * 46)
    print(f"总耗时 {time.time()-t_all:.1f} 秒")
    for t, dt, rc, _ in logs:
        print(f"  {t:12s} {dt:6.1f}s  {'OK' if rc == 0 else '失败'}")
    print("成品：", xlsx)

    # 出表后形态自检：把"看着像问题其实不是"的几处先摆出来，免得再去翻表排查
    fj = json.load(open(os.path.join(W, "final.json"), encoding="utf-8"))
    cnt = {}
    for it in fj["items"]:
        p = it.get("pkg2", "")
        cnt[p] = cnt.get(p, 0) + 1
    names = {str(x.get("id")): x.get("name", "") for x in (cfg.get("packages") or [])}
    empty = sorted([k for k, v in cnt.items() if v == 0] or
                   [f"{k:02d}" for k in range(1, 12) if f"{k:02d}" not in cnt])
    print("\n形态自检（这就是最终形态，不是缺陷，不要再去改版面）：")
    if noprice:
        print("  封面合同总价：待定（空白清单，报价后确定）")
        print("  金额列：合同单价/合同收入/投标单价/投标合价/甲供材两列 全空，等你或投标人填")
        print("  合计行：每个标段最后一行「合　计（本标段共 N 条清单）」，金额格留空")
    else:
        print(f"  封面合同总价：{cfg.get('total', 0):,.2f} 元（含税）")
        print("  金额列：已按 k 反算填好，SUM 应与合同总价一致")
    print(f"  标段 {len(cnt)} 个、条目 {len(fj['items'])} 条；空标段 {len(empty)} 个"
          + (f"：{'、'.join(names.get(e, e) for e in empty)}（整页保留，不删）" if empty else ""))
    print("  空标段页仍有标题/说明/合计/脚注，是定稿惯例；用户没提版面问题就不要动。")
    if noprice:
        print("说明：纯招标清单，只出工程量，金额列留空。")


if __name__ == "__main__":
    main()
