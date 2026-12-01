# -*- coding: utf-8 -*-
"""reclass_by_name.py —— 按「项目名称」重判标段，给自编编码的报价书用

有些投标报价（如"土建+安装"合并报价）把清单编码重排成 01=土建 / 02=装饰 /
03=安装 的三段式，章节号跟国标 12 位编码对不上（010501 可能是"特种门"，
010803 可能是"保温隔热屋面"）。这时候按编码判包会大面积判错，只能看名称。

用法：
    python reclass_by_name.py <work_dir> [config.json]
"""
import json
import os
import re
import sys
from collections import defaultdict

# 命中即停，顺序不能乱：消防要先于安装，"构造柱"要先于"柱"
RULES = [
    ("11", ["消火栓", "喷淋", "自喷", "水喷雾", "气体灭火", "灭火器", "火灾报警", "火灾自动报警",
            "报警阀", "消防泵", "消防水箱", "消防水池", "消防电源", "电气火灾", "防火门监控",
            "应急照明", "疏散指示", "消防广播", "消防"]),
    ("10", ["给排", "给水", "排水", "直饮水", "采暖", "地暖", "通风", "空调", "防排烟", "风机",
            "风管", "强电", "弱电", "电气", "照明", "配电", "电缆", "桥架", "配管", "配线",
            "防雷", "接地", "智能化", "监控", "广播", "网络", "电视", "变配电", "变压器",
            "柴油发电", "电梯", "光伏", "套管", "阀门", "管道", "水泵", "水箱", "母线", "插座",
            "开关", "灯具", "桥架"]),
    ("07", ["外墙", "外墙面", "外檐", "真石漆", "外墙涂料", "外墙保温", "保温隔热", "保温"]),
    ("08", ["门", "窗", "幕墙", "百叶", "卷帘"]),
    ("06", ["砌块", "砖墙", "砖砌", "砌体", "砌筑", "构造柱", "圈梁", "过梁", "女儿墙",
            "填充墙", "隔墙", "钢丝网"]),
    ("04", ["防水", "卷材", "涂膜", "止水带", "闭水", "屋面"]),
    ("03", ["桩", "凿桩头", "声测管", "钢筋笼", "褥垫层"]),
    ("02", ["支护", "锚杆", "喷射混凝土", "降水", "井点", "护坡", "土钉", "冠梁"]),
    ("01", ["挖土", "挖一般土方", "挖基础土方", "回填", "余方", "弃置", "清底", "土方", "外运"]),
    ("09", ["楼面", "地面", "墙面", "墙柱面", "顶棚", "天棚", "吊顶", "涂料", "油漆", "面砖",
            "踢脚", "台阶", "坡道", "栏杆", "扶手", "雨棚", "装饰", "抹灰", "找平", "块料",
            "石材", "吊顶", "壁纸", "窗台板", "隔断"]),
    ("05", ["混凝土", "钢筋", "模板", "梁", "板", "柱", "墙", "基础", "楼梯", "垫层", "预埋",
            "刚性", "支撑", "台阶", "散水"]),
]


RULES_ID = tuple(f"{i:02d}" for i in range(1, 12))


def pkg_by_name(name, feat=""):
    s = name or ""
    f = (feat or "")[:60]
    # 结构构件先认：「直形墙（地下室外墙）」是混凝土墙，不能因为带"外墙"就归 07
    if re.search(r"混凝土|钢筋混凝土|钢筋$|模板|直形墙|剪力墙|有梁板|矩形梁|满堂基础|"
                 r"独立基础|筏板|构造柱|圈梁|过梁", s) and not re.search(r"防水|保温|涂料|面砖|抹灰|卷材", s):
        if re.search(r"砌|砖", s) and re.search(r"构造柱|圈梁|过梁", s):
            return "06"
        return "05"
    for pid, kws in RULES:
        if any(k in s for k in kws):
            return pid
    return "05"


def main(work, cfgp=None):
    fp = os.path.join(work, "final.json")
    d = json.load(open(fp, encoding="utf-8"))
    items = d["items"]
    cfgp = cfgp or os.path.join(work, "config.json")
    if os.path.exists(cfgp):
        cfg = json.load(open(cfgp, encoding="utf-8"))
        ids = {p["id"] for p in cfg.get("packages", [])}
        if not set(RULES_ID) <= ids:
            print(f"⚠ 当前 config 的标段编号是 {sorted(ids)}，不是 01~11；"
                  f"名称判包按房建 11 包写死，请先确认标段划分或用 --type 换预设。")
            return
    changed = 0
    for it in items:
        p = pkg_by_name(it["name"], it.get("feat2") or it.get("feat"))
        if p != it.get("pkg2"):
            changed += 1
        it["pkg2"] = p
    json.dump(d, open(fp, "w", encoding="utf-8"), ensure_ascii=False, indent=0)

    agg = defaultdict(lambda: [0, 0.0])
    for it in items:
        agg[it["pkg2"]][0] += 1
        agg[it["pkg2"]][1] += it["rev"]
    print(f"按名称重判：改判 {changed} 条 / 共 {len(items)} 条")
    for k in sorted(agg):
        print(f"  {k} {agg[k][0]:5d} 条 {agg[k][1]:>16,.2f}")
    print("SUM", f"{sum(v[1] for v in agg.values()):,.2f}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
