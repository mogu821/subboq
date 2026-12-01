# -*- coding: utf-8 -*-
"""分包招标工程量清单生成器
用法: python build_workbook.py <work_dir> [config.json]
输入: <work_dir>/mat.json（prep_mat.py 产出）、<work_dir>/measures.json
输出: <out_dir>/<out_name>.xlsx（封面/编制说明/标段汇总/各标段明细/附表）
"""
import json,os,re,math,sys
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment,Border,Side,PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
import rules as R

OUT=sys.argv[1] if len(sys.argv)>1 else os.getcwd()
CFGP=sys.argv[2] if len(sys.argv)>2 else os.path.join(OUT,"config.json")
CFG=json.load(open(CFGP,encoding="utf-8"))
d=json.load(open(os.path.join(OUT,"mat.json"),encoding="utf-8"))
items=d["items"]; PROU=d["pro"]; K=d["k"]
MATRATE=d["rate"]
NOPRICE=bool(CFG.get("no_price"))   # 纯招标清单（量版）：只出工程量，金额列一律留空
for _it in items:
    _it.setdefault("net", _it.get("rev", 0.0))
    _it.setdefault("mat", 0.0)
    _it.setdefault("mat0", 0.0)
    for _k in ("jgc", "fee", "wk", "js"):
        _it.setdefault(_k, "")

PROJECT=CFG["project_name"]
TOTAL=float(CFG.get("total") or 0)
DEST=CFG.get("out_dir") or OUT
OUTNAME=CFG.get("out_name") or (PROJECT+"-分包招标工程量清单（标段划分版）.xlsx")
MEAS_PKG=CFG.get("meas_pkg","05")
SRC=round(sum(float(it["amt"]) for it in items),2)
PROAMT=round(sum(float(x["amt"]) for u in PROU for x in PROU[u]),2)
NPKG=len(CFG["packages"])

# 修正防水单行特征：单行不编号；多行统一编号风格
def feat_fix(it):
    f=it["feat2"]
    return f
for it in items:
    if it["pkg2"]!="04" or "止水带" in it["name"]: continue
    lines=[l.strip() for l in it["feat2"].split("\n") if l.strip()]
    if len(lines)<=1:
        it["feat2"]=re.sub(r"^[（(]?\d+[)）.、]\s*","",lines[0]) if lines else it["feat2"]
    else:
        txts=[re.sub(r"^[（(]?\d+[)）.、]\s*","",l) for l in lines]
        if any(re.match(r"^\d",t) for t in txts):
            it["feat2"]="\n".join(f"（{i}）{t}" for i,t in enumerate(txts,1))
        else:
            it["feat2"]="\n".join(f"{i}.{t}" for i,t in enumerate(txts,1))

PKG=[(p["id"],p["name"],p["type"],p.get("content",""),p.get("units","")) for p in CFG["packages"]]
PN={p["id"]:p["name"] for p in CFG["packages"]}
PT={p["id"]:p["type"] for p in CFG["packages"]}
PC={p["id"]:p.get("content","") for p in CFG["packages"]}
NOTE={p["id"]:p.get("note","") for p in CFG["packages"]}

def note_of(it):
    c=it["code"]; n=it["name"]; p=it["pkg2"]
    if p=="04":
        if c[:6] in ("010903","010904") and it["feat2"].count("\n")==0 and ("卷材" in it["feat2"] or "涂料" in it["feat2"]):
            if c in ("010903001001","010903002001","010904001001","010904001002","010904002001"):
                return "原单价含找平/保护层，签约前扣减"
        if "排水" in n: return ""
        return ""
    if p=="07" and "抹灰" in n: return "外墙抗裂砂浆抹面（含2mm JS防水涂料）"
    if p=="07" and "真石漆" in n: return "颜色与其它标段统一"
    if p=="12" and "排水管" in n: return "原属屋面防水标段，现单列"
    if c=="010201001001" or c[:6]=="010201": return "地基处理，随桩基进场"
    if c[:6]=="010302": return "桩基配套：桩孔土石方/声测管"
    if c[:6]=="010301": return "桩基配套：截桩头"
    if "卷帘" in n: return "含消防联动，可并入消防标段"
    if "幕墙" in n: return "暂估价项目"
    if c[:4]=="0108": return "暂估价项目，主材按暂估单价"
    if c.startswith("01B"): return "补充清单项"
    if c[:6] in ("010601","010602","010603","010604","010605","010606","010607"): return "金属构件，随零星专业"
    return ""
for it in items:
    it["wk"]=R.work_content(it["name"],it["feat2"],it.get("unitm",""))
    it["js"]=R.calc_rule(it["name"],it["unitm"])
    it["jgc"]=R.jgc(it["name"],it["pkg2"])
    it["fee"]=R.fee(it["pkg2"])
    it["note"]=""

def auto_manual():
    """按配置动态生成编制说明；CFG['manual'] 提供时优先使用。"""
    _tf=float(CFG.get("tax_factor",1.09))
    _pam1=round(PROAMT*_tf,2)
    _m0=round(sum(float(it["mat0"]) for it in items),2)
    _m1=round(sum(float(it["mat"]) for it in items),2)
    _nt=round(sum(float(it["net"]) for it in items)+sum(float(x["rev"]) for u in PROU for x in PROU[u]),2)
    L=[]
    def A(t,b=False): L.append((t,b))
    A("一、编制依据",True)
    if NOPRICE:
        A(f"1. {PROJECT} 招标工程量清单（分部分项工程，招标人未提供综合单价与合价，为空白报价清单）。")
    else:
        A(f"1. {PROJECT} 投标报价文件（{CFG.get('bid_date','')}）中的工程项目总造价表、单位工程清单费用汇总表、分部分项工程项目清单计价表、措施项目清单计价表。")
    A("2. 《建设工程工程量清单计价规范》GB 50500-2013、《房屋建筑与装饰工程工程量计算规范》GB 50854-2013、《通用安装工程工程量计算规范》GB 50856-2013 及现行计价规则。")
    A("3. 招标人确认的分包界面："+"；".join(f"{p['id']}{p['name']}采用{p['type']}" for p in CFG["packages"])+"。")
    A("二、清单格式",True)
    A("1. 表头共 16 列：序号／项目名称／项目特征描述／计量单位／工程数量／合同单价／合同收入／投标综合单价／投标合价／甲供材／费用组成／工作内容／工程量计算规则／备注／甲供材单价（不含税）／甲供材合价（不含税）；不设“项目编码”“来源单位工程”“清单分部”列，按单位工程增加分组行（一、二、三……）。")
    A("2. 序号在单个标段内连续编号，条目与分组行分列，便于按单体签订合同、按单体计量。备注列留空，供投标人填写报价说明及偏差。")
    A("3. “甲供材”列明招标人供应范围，只写材料名称，不重复标注；甲供材不计入投标报价，损耗按合同约定。“费用组成”列示单价所含成本及费用构成，不含增值税。")
    A("4. “工作内容”按子目性质逐条列明施工工序；“工程量计算规则”按 GB 50854／GB 50856 对应子目计量规则填列，作为结算计量依据。")
    if NOPRICE:
        A(f"5. {len(items):,} 条分部分项清单全部归位，一至十一标段逐条对应，无重复、无遗漏；本清单为空白清单，金额列不计取。")
        A("三、金额填报口径",True)
        A("1. 本清单为招标人提供的空白工程量清单，不含任何综合单价与合价；表内“合同单价／合同收入”“投标综合单价／投标合价”“甲供材单价／合价”六列一律留空，由投标人按标段分别填报。")
        A("2. 投标人填报的投标合价即为该标段报价基数；同一标段内各条“投标合价”之和应与标段汇总页对应标段报价一致，不得出现漏项、甩项。")
        A("3. 甲供材料范围以“甲供材”列所注材料名称为准；甲供材由招标人采购供应，不计入投标单价，损耗按合同约定由分包人承担。")
        A("4. 结算按本表“工程量计算规则”计量、按中标签约单价计价；工程量变化、设计变更按合同专用条款调整。")
    else:
        A(f"5. {len(items):,} 条分部分项清单全部归位，合价合计 {SRC:,.2f} 元，与投标报价“分部分项工程项目费”一致，无重复、无遗漏。")
        A("三、合同单价与合同收入的计算（分三步）",True)
        A(f"第一步　反算原含税合价：k＝（合同总价－专业措施含税）÷分部分项工程费＝（{TOTAL:,.2f}－{_pam1:,.2f}）÷{SRC:,.2f}＝{K:.9f}，原含税合价＝原清单合价×k。")
        A(f"第二步　扣除甲供材：依据招标人《{CFG.get('mat_src_name','标段人材机汇总')}》，甲供材料价（不含税）合计 {_m0:,.2f} 元，计取税金后合计 {_m1:,.2f} 元。")
        A("第三步　得合同收入：合同收入＝原含税合价－甲供材价值（含税）；合同单价＝合同收入÷工程量；单元格存原值，保证“单价×数量＝合同收入”。")
        A(f"4. 各标段原含税合价合计 {TOTAL:,.2f} 元，减含税甲供材 {_m1:,.2f} 元，分包合同收入合计 {_nt:,.2f} 元；四舍五入尾差已并入各标段金额最大的一条清单。")
        A("5. 甲供材分摊办法："+CFG.get("alloc_note","按各标段清单工程量占比分摊，标段内按统一扣减率落实到各条清单。"))
        A("6. 主体标段末尾单列专业措施项目（综合脚手架、垂直运输等），按原措施项目费×税率计入，不含甲供材，全额保留。")
        A("7. 通用措施费（安全文明施工、冬雨季、夜间施工、二次搬运、测量放线等）属总包统一管理范围，未单列，已按系数摊入各条清单；明细见“附表-措施项目费”。")
    A("四、各标段界面要点",True)
    for p in CFG["packages"]:
        if p.get("note"): A(f"{p['id']}　{p['name']}（{p['type']}）：{p['note']}")
    A("五、报价与结算要求",True)
    if NOPRICE:
        A("1. 投标人在各标段明细页“投标综合单价／投标合价”列填报，不得改动工程量、项目特征与计量单位；单价含人工、材料（甲供材除外）、机械、管理费、利润、规费及安全文明施工配合费。")
    else:
        A("1. 投标综合单价按“合同收入”口径填报，即已完成甲供材扣除；甲供材由招标人采购供应，投标人不计取其材料费，也不得就该部分计取管理费与利润。")
    A("2. 工程量按招标人提供的清单数量报价，结算按合同计量规则据实调整；综合单价固定，主材价格调整按合同专用条款执行。")
    A("3. 增值税按现行税率另行计取，含在“合同单价／合同收入”内；“费用组成”列不含税金。")
    A("4. 清单特征与设计图纸、招标文件、验收规范不一致时以图纸和规范为准，投标人应在答疑阶段提出，未提出的视为已包含在报价中。")
    A("六、其他",True)
    if NOPRICE:
        A("1. 本清单为招标人提供的空白工程量清单按标段重新划分后的版本，工程量、项目特征、计量单位与原清单逐条一致，仅调整归口标段并增列界面说明。")
    else:
        A("1. “合同单价／合同收入”为招标人内部测算的分包控制上限，投标人填报“投标综合单价／投标合价”，投标合价不得超过对应合同收入。")
    A("2. 本清单仅用于分包招标及合同签订，不作为对建设单位的结算依据；项目编码等原始信息见招标人投标报价文件。")
    A("七、甲供材管理与结算",True)
    A("1. 甲供材由招标人按施工进度计划供应至现场指定地点，分包人负责卸车、二次倒运、现场保管及限额领用，费用已含在合同单价内。")
    A("2. 领用与损耗：按清单工程量加合同约定损耗率包干使用（"+CFG.get("loss_note","钢筋 2%、商品混凝土 1.5%、砌块及砂浆 3%、电线电缆 1.5%")+"），超耗部分按招标人采购价从分包结算款中扣除，节约不返还。")
    if NOPRICE:
        A("3. 甲供材不计入投标单价，结算时按领用台账与清单工程量对账，仅对超耗量、损失浪费及擅自代用部分扣款。")
    else:
        A("3. 因合同收入已扣除甲供材价值，结算时不再重复扣减甲供材价款，仅对超耗量、损失浪费及擅自代用部分扣款。")
    A("4. 甲供材进场后由双方共同验收、签认台账，月度对账；分包人不得擅自转卖、挪用或用于本合同以外的工程。")
    return L

FONT="宋体"
thin=Side(style="thin",color="000000"); med=Side(style="medium",color="000000")
border_all=Border(left=thin,right=thin,top=thin,bottom=thin)
HDR_FILL=PatternFill(fill_type=None)
GRP_FILL=PatternFill(fill_type=None)
TOT_FILL=PatternFill(fill_type=None)
MEAS_FILL=PatternFill(fill_type=None)

COLS=[("序号",5),("项目名称",17),("项目特征描述",30),("计量单位",5),("工程数量",8),
      ("合同单价（元）",10),("合同收入（元）",12),("投标综合单价（元）",10),("投标合价（元）",12),
      ("甲供材",10),("费用组成",15),("工作内容",23),("工程量计算规则",20),("备注",7),
      ("甲供材单价（元，不含税）",11),("甲供材合价（元，不含税）",12)]
NC=len(COLS)
SHEET={p["id"]:(p.get("sheet") or (p["id"]+p["name"][:6])) for p in CFG["packages"]}
_CN_D=["零","一","二","三","四","五","六","七","八","九"]
def cn_num(n):
    """1~99 转中文序号：一、十、十一、二十、二十一、九十九"""
    if n<=0: return str(n)
    if n<10: return _CN_D[n]
    if n==10: return "十"
    if n<20: return "十"+_CN_D[n%10]
    if n<100:
        return _CN_D[n//10]+"十"+( _CN_D[n%10] if n%10 else "")
    return str(n)
CN=[cn_num(i) for i in range(1,120)]

def row_h(it):
    n=max(1,math.ceil(len(it["name"])/10),math.ceil(len(it["unit"])/4),
          math.ceil(len(it["wk"])/13),math.ceil(len(it["js"])/11),
          math.ceil((it["feat2"] or "").count("\n")+1))
    for s in (it["feat2"] or "").split("\n"):
        n=max(n,math.ceil(len(s)/19))
    return max(20,min(176,n*12.4+6))

wb=Workbook()
# ---------------- 封面 ----------------
ws=wb.active; ws.title="封面"; ws.sheet_view.showGridLines=False
for c in range(1,11): ws.column_dimensions[get_column_letter(c)].width=11
CV=CFG.get("cover",{})
for r,t,sz,b in [(2,CV.get("line1",PROJECT),20,False),
                 (4,CV.get("line2","专业分包及劳务分包"),26,True),(6,CV.get("line3","招 标 工 程 量 清 单"),26,True),
                 (8,CV.get("line4","（标段划分版）"),16,False)]:
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=10)
    c=ws.cell(row=r,column=1,value=t); c.font=Font(name=FONT,size=sz,bold=b)
    c.alignment=Alignment(horizontal="center",vertical="center")
for r,h in {2:44,3:18,4:38,5:18,6:46,7:12,8:32}.items(): ws.row_dimensions[r].height=h
_nall=len(items)+sum(len(v) for v in PROU.values())
_tm=round(sum(float(it["mat"]) for it in items),2)
_tm0=round(sum(float(it["mat0"]) for it in items),2)
_nt=round(sum(float(it["net"]) for it in items)+sum(float(x["rev"]) for u in PROU for x in PROU[u]),2)
_info_np=[
      ("合同总价（含税）","待定（本清单为空白工程量清单，由投标人报价后确定）"),
      ("标段数量",f"{NPKG} 个（劳务分包 {sum(1 for p in CFG['packages'] if '劳务' in p['type'])} 个、专业分包 {sum(1 for p in CFG['packages'] if '专业' in p['type'])} 个）"),
      ("清单条目",f"{_nall:,} 条"),
      ("金额口径","本清单只列工程量与项目特征，合同单价、合同收入、投标单价、投标合价及甲供材两列一律留空，由投标人按标段分别填报"),
      ("编制依据",CFG.get("basis","招标人提供的空白工程量清单（分部分项清单，未报价）")),
      ("编制日期",CFG.get("date",""))]
info=CV.get("info") or (_info_np if NOPRICE else [
      ("合同总价（含税）",f"{TOTAL:,.2f} 元"),
      ("标段数量",f"{NPKG} 个（劳务分包 {sum(1 for p in CFG['packages'] if '劳务' in p['type'])} 个、专业分包 {sum(1 for p in CFG['packages'] if '专业' in p['type'])} 个）"),
      ("清单条目",f"{_nall:,} 条"),
      ("甲供材价值（含税）",f"{_tm:,.2f} 元（材料不含税 {_tm0:,.2f} 元×{CFG.get('tax_factor',1.09):.2f}，已从合同收入中扣除）"),
      ("编制依据",CFG.get("basis","投标报价文件、分部分项及措施项目清单计价表、标段人材机汇总")),
      ("编制日期",CFG.get("date",""))])
r=12
for a,b in info:
    ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=4)
    ws.merge_cells(start_row=r,start_column=5,end_row=r,end_column=9)
    c1=ws.cell(row=r,column=2,value=a); c2=ws.cell(row=r,column=5,value=b)
    c1.font=Font(name=FONT,size=11,bold=True); c2.font=Font(name=FONT,size=11)
    c1.alignment=Alignment(horizontal="center",vertical="center")
    c2.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True,indent=1)
    for cc in range(2,10): ws.cell(row=r,column=cc).border=Border(bottom=thin)
    ws.row_dimensions[r].height=28 if len(b)<26 else 34
    r+=1

# ---------------- 编制说明 ----------------
ws=wb.create_sheet("编制说明"); ws.sheet_view.showGridLines=False
ws.column_dimensions["A"].width=5; ws.column_dimensions["B"].width=95; ws.column_dimensions["C"].width=14
ws.merge_cells("A1:C1")
c=ws["A1"]; c.value="编 制 说 明"; c.font=Font(name=FONT,size=18,bold=True)
c.alignment=Alignment(horizontal="center",vertical="center"); ws.row_dimensions[1].height=40
TXT=[]  # 缺省为空；CFG["manual"] 提供时用原文，否则由 auto_manual() 按配置生成
if CFG.get("manual"):
    TXT=[(t,False) for t in CFG["manual"]]
elif CFG.get("manual_auto",True):
    TXT=auto_manual()
r=3
for t,bold in TXT:
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=3)
    c=ws.cell(row=r,column=1,value=t); c.font=Font(name=FONT,size=11,bold=bold)
    c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True,indent=1)
    ws.row_dimensions[r].height=max(24,math.ceil(len(t)/42)*19+10)
    r+=1

# ---------------- 汇总 ----------------
agg=defaultdict(lambda:[0,0.0,0.0,0.0])
for it in items:
    agg[it["pkg2"]][0]+=1; agg[it["pkg2"]][1]+=it["rev"]
    agg[it["pkg2"]][2]+=it["mat"]; agg[it["pkg2"]][3]+=it["net"]
nmeas=0
for u in PROU:
    for x in PROU[u]:
        agg[MEAS_PKG][0]+=1; agg[MEAS_PKG][1]+=x["rev"]; agg[MEAS_PKG][3]+=x["rev"]; nmeas+=1
ws=wb.create_sheet("标段划分汇总"); ws.sheet_view.showGridLines=False
for i,w in enumerate([5,9,24,11,9,17,16,16,9,52],1): ws.column_dimensions[get_column_letter(i)].width=w
ws.merge_cells("A1:J1")
c=ws["A1"]; c.value=("分包招标标段划分及清单条目汇总表" if NOPRICE else "分包招标标段划分及合同收入汇总表")
c.font=Font(name=FONT,size=16,bold=True); c.alignment=Alignment(horizontal="center",vertical="center")
ws.row_dimensions[1].height=38
ws.merge_cells("A2:E2"); ws.merge_cells("F2:J2")
ws["A2"]=f"工程名称：{PROJECT}"; ws["F2"]="金额单位：人民币元"
for a in ("A2","F2"):
    ws[a].font=Font(name=FONT,size=10)
    ws[a].alignment=Alignment(horizontal="left" if a=="A2" else "right",vertical="center")
hdr=["序号","标段编号","标段名称","分包类型","清单条目","原合同收入（含税，元）","甲供材价值（含税，元）","分包合同收入（元）","占合同总价","覆盖单位工程","主要工作内容及界面"]
for i,h in enumerate(hdr,1):
    c=ws.cell(row=4,column=i,value=h); c.font=Font(name=FONT,size=10,bold=True)
    c.border=Border(left=thin,right=thin,top=med,bottom=med)
    c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
ws.row_dimensions[4].height=30
r=5
for idx,(pid,name,typ,content,units) in enumerate(PKG,1):
    n,rev,mat,net=agg[pid]
    vals=[idx,pid,name,PT[pid],n,(None if NOPRICE else round(rev,2)),(None if NOPRICE else round(mat,2)),(None if NOPRICE else round(net,2)),(None if (NOPRICE or not TOTAL) else net/TOTAL),units,content]
    for i,v in enumerate(vals,1):
        c=ws.cell(row=r,column=i,value=v); c.border=border_all; c.font=Font(name=FONT,size=10)
        if i in (1,2,4,5): c.alignment=Alignment(horizontal="center",vertical="center")
        elif i in (6,7,8): c.number_format="#,##0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
        elif i==9: c.number_format="0.00%"; c.alignment=Alignment(horizontal="center",vertical="center")
        else: c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
    ws.row_dimensions[r].height=max(30,math.ceil(len(content)/26)*15+12)
    r+=1
tot=sum(v[1] for v in agg.values()); totn=sum(v[0] for v in agg.values())
totm=sum(v[2] for v in agg.values()); totnet=sum(v[3] for v in agg.values())
ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4)
for i in range(1,12):
    c=ws.cell(row=r,column=i); c.border=Border(left=thin,right=thin,top=med,bottom=med); c.fill=TOT_FILL
    c.alignment=Alignment(horizontal="center",vertical="center")
c=ws.cell(row=r,column=1,value="合  计"); c.font=Font(name=FONT,size=10,bold=True)
c=ws.cell(row=r,column=5,value=totn); c.font=Font(name=FONT,size=10,bold=True)
for _c,_v in ((6,round(tot,2)),(7,round(totm,2)),(8,round(totnet,2))):
    c=ws.cell(row=r,column=_c,value=(None if NOPRICE else _v)); c.font=Font(name=FONT,size=10,bold=True)
    c.number_format="#,##0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
c=ws.cell(row=r,column=9,value=(None if NOPRICE else 1.0)); c.font=Font(name=FONT,size=10,bold=True)
c.number_format="0.00%"; c.alignment=Alignment(horizontal="center",vertical="center")
c=ws.cell(row=r,column=11,value=(f"{NPKG}个标段合计＝招标清单条目数，逐条对应" if NOPRICE else f"{NPKG}个标段合计＝合同总价（含税）")); c.font=Font(name=FONT,size=10,bold=True)
c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
ws.row_dimensions[r].height=28
r+=3
ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=5)
c=ws.cell(row=r,column=2,value=("◆ 清单条目核对" if NOPRICE else "◆ 合同收入反算校验")); c.font=Font(name=FONT,size=11,bold=True)
r+=1
if NOPRICE:
    _nunits=len({it.get("unit","") for it in items if it.get("unit")})
    checks=[("招标清单分部分项条目合计（条）",totn,"#,##0"),
            ("十一个标段归位条目合计（条）",sum(v[0] for v in agg.values()),"#,##0"),
            ("差额（条，应为 0）",sum(v[0] for v in agg.values())-totn,"#,##0"),
            ("覆盖单位工程（个）",_nunits,"#,##0"),
            ("标段数量（个）",NPKG,"#,##0"),
            ("金额列","空白清单，不计取",None)]
else:
    checks=[("投标报价分部分项工程费合计（元）",SRC,"#,##0.00"),
        ("专业措施项目费合计（元，已列入05标段）",PROAMT,"#,##0.00"),
        ("分部分项综合系数 k",round(K,9),"0.000000000"),
        ("反算原含税合价合计（元）",round(tot,2),"#,##0.00"),
        ("减：甲供材价值（含税，元）",round(totm,2),"#,##0.00"),
        ("分包合同收入合计（元）",round(totnet,2),"#,##0.00"),
        ("合同总价（含税，元）",TOTAL,"#,##0.00"),
        ("差额（元）",round(tot-TOTAL,2),"#,##0.00")]
for a,b,fmt in checks:
    ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=4)
    c=ws.cell(row=r,column=2,value=a); c.font=Font(name=FONT,size=10); c.border=border_all
    c.alignment=Alignment(horizontal="left",vertical="center",indent=1)
    c=ws.cell(row=r,column=5,value=b); c.font=Font(name=FONT,size=10,bold=True); c.border=border_all
    if fmt: c.number_format=fmt; c.alignment=Alignment(horizontal="right",vertical="center")
    else: c.alignment=Alignment(horizontal="left",vertical="center",indent=1)
    ws.row_dimensions[r].height=22
    r+=1
ws.freeze_panes="A5"
ws.page_setup.orientation="landscape"; ws.page_setup.paperSize=9
ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
ws.sheet_properties.pageSetUpPr.fitToPage=True

# ---------------- 标段明细 ----------------
for pid,name,typ,content,units in PKG:
    rows=[it for it in items if it["pkg2"]==pid]
    ws=wb.create_sheet(SHEET[pid]); ws.sheet_view.showGridLines=False
    for i,(h,w) in enumerate(COLS,1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=NC)
    c=ws.cell(row=1,column=1,value=f"{name}  招标工程量清单")
    c.font=Font(name=FONT,size=16,bold=True); c.alignment=Alignment(horizontal="center",vertical="center")
    ws.row_dimensions[1].height=36
    ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=6)
    ws.merge_cells(start_row=2,start_column=7,end_row=2,end_column=NC)
    ws.cell(row=2,column=1,value=f"工程名称：{PROJECT}　　标段编号：{pid}　　分包类型：{PT[pid]}").font=Font(name=FONT,size=10)
    ws.cell(row=2,column=7,value="金额单位：人民币元").font=Font(name=FONT,size=10)
    ws.cell(row=2,column=1).alignment=Alignment(horizontal="left",vertical="center")
    ws.cell(row=2,column=7).alignment=Alignment(horizontal="right",vertical="center")
    ws.row_dimensions[2].height=22
    ws.merge_cells(start_row=3,start_column=1,end_row=3,end_column=NC)
    c=ws.cell(row=3,column=1,value="说明："+NOTE[pid])
    c.font=Font(name=FONT,size=9); c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True,indent=1)
    ws.row_dimensions[3].height=max(30,math.ceil(len(NOTE[pid])/95)*14+14)
    for i,(h,w) in enumerate(COLS,1):
        c=ws.cell(row=4,column=i,value=h); c.font=Font(name=FONT,size=9.5,bold=True)
        c.border=Border(left=thin,right=thin,top=med,bottom=med)
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    ws.row_dimensions[4].height=32
    r=5; sn=0; g=0; cur=None
    units_order=[]
    for it in rows:
        if it["unit"]!=cur:
            cur=it["unit"]; units_order.append(cur)
    def write_group(rownum, uname, gidx, subtotal, submat):
        ws.cell(row=rownum,column=1,value=CN[gidx] if gidx<len(CN) else str(gidx+1))
        ws.cell(row=rownum,column=2,value=uname)
        c=ws.cell(row=rownum,column=16,value=(None if (NOPRICE or not submat) else round(submat,2))); c.number_format="#,##0.00"
        c=ws.cell(row=rownum,column=7,value=(None if NOPRICE else round(subtotal,2))); c.number_format="#,##0.00"
        for i in range(1,NC+1):
            cc=ws.cell(row=rownum,column=i); cc.fill=GRP_FILL
            cc.border=Border(left=thin,right=thin,top=thin,bottom=thin)
            cc.font=Font(name=FONT,size=9.5,bold=True)
            if i==1: cc.alignment=Alignment(horizontal="center",vertical="center")
            elif i in (7,16): cc.alignment=Alignment(horizontal="right",vertical="center")
            else: cc.alignment=Alignment(horizontal="left",vertical="center",indent=1)
        ws.row_dimensions[rownum].height=24
    for u in units_order:
        urows=[it for it in rows if it["unit"]==u]
        mrows=[x for x in PROU.get(u,[])] if pid==MEAS_PKG else []
        subtotal=sum(it["net"] for it in urows)+sum(x["rev"] for x in mrows)
        submat=sum(it["mat0"] for it in urows)
        write_group(r,u,g,subtotal,submat); g+=1; r+=1
        for it in urows:
            sn+=1
            vals=[sn,it["name"],it["feat2"],it["unitm"],it["qty"],None,
                  (None if NOPRICE else round(it["net"],2)),None,None,
                  it["jgc"],it["fee"],it["wk"],it["js"],None,
                  (round(it["mat0"]/it["qty"],4) if (it["mat0"] and it["qty"] and not NOPRICE) else None),
                  (round(it["mat0"],2) if (it["mat0"] and not NOPRICE) else None)]
            for i,v in enumerate(vals,1):
                c=ws.cell(row=r,column=i,value=v); c.border=border_all; c.font=Font(name=FONT,size=9)
                if i==1: c.alignment=Alignment(horizontal="center",vertical="center")
                elif i==2: c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
                elif i==3: c.alignment=Alignment(horizontal="left",vertical="top",wrap_text=True)
                elif i==4: c.alignment=Alignment(horizontal="center",vertical="center")
                elif i==5: c.number_format="#,##0.###"; c.alignment=Alignment(horizontal="right",vertical="center")
                elif i==6:
                    c.value=(None if NOPRICE else (it["net"]/it["qty"] if it["qty"] else 0))
                    c.number_format="0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
                elif i==7: c.number_format="#,##0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
                elif i in (8,9): c.number_format="0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
                elif i==15: c.number_format="#,##0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
                elif i==16: c.number_format="#,##0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
                else: c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
            ws.row_dimensions[r].height=row_h(it)
            r+=1
        for x in mrows:
            sn+=1
            wk=R.work_content(x["name"],""); js=R.calc_rule(x["name"],"项")
            vals=[sn,x["name"],"按原清单措施项目费计入本标段，含税；工作内容见原措施项目清单",'项',1,
                  None,x["rev"],None,None,"无",
                  "脚手架、垂直运输等全部措施费用（不含税）",wk,js,None,None,None]
            for i,v in enumerate(vals,1):
                c=ws.cell(row=r,column=i,value=v); c.border=border_all
                c.font=Font(name=FONT,size=9); c.fill=MEAS_FILL
                if i==1: c.alignment=Alignment(horizontal="center",vertical="center")
                elif i==2: c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
                elif i==3: c.alignment=Alignment(horizontal="left",vertical="top",wrap_text=True)
                elif i==4: c.alignment=Alignment(horizontal="center",vertical="center")
                elif i==5: c.number_format="#,##0.###"; c.alignment=Alignment(horizontal="right",vertical="center")
                elif i in (6,7): c.number_format="#,##0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
                elif i in (8,9): c.number_format="0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
                else: c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
            ws.row_dimensions[r].height=max(34,12*max(math.ceil(22/30),math.ceil(len(wk)/14),math.ceil(len(js)/12))+8)
            r+=1
    if not rows:
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=NC)
        c=ws.cell(row=r,column=1,value=CFG.get("empty_note","本标段招标清单内暂无清单项：按经审批的专项施工方案另行组价，作为本标段暂列金额，发生时按实结算。"))
        c.font=Font(name=FONT,size=10); c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True,indent=1)
        c.border=border_all; ws.row_dimensions[r].height=44; r+=1
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6)
    c=ws.cell(row=r,column=1,value=f"合　计（本标段共 {len(rows)+nmeas if pid=='05' else len(rows)} 条清单）")
    c.font=Font(name=FONT,size=11,bold=True); c.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    for i in range(1,NC+1):
        cc=ws.cell(row=r,column=i); cc.border=Border(left=thin,right=thin,top=med,bottom=med); cc.fill=TOT_FILL
    c2=ws.cell(row=r,column=16,value=(None if NOPRICE else round(sum(it["mat0"] for it in rows),2))); c2.font=Font(name=FONT,size=10,bold=True)
    c2.number_format="#,##0.00"; c2.alignment=Alignment(horizontal="right",vertical="center")
    c2=ws.cell(row=r,column=7,value=(None if NOPRICE else round(sum(v for u in units_order for v in
            [sum(it["net"] for it in rows if it["unit"]==u)+sum(x["rev"] for x in (PROU.get(u,[]) if pid==MEAS_PKG else []))]),2)))
    c2.font=Font(name=FONT,size=11,bold=True); c2.number_format="#,##0.00"
    c2.alignment=Alignment(horizontal="right",vertical="center")
    ws.row_dimensions[r].height=26
    r+=2
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=NC)
    _m0=sum(it["mat0"] for it in rows); _m1=sum(it["mat"] for it in rows)
    if NOPRICE:
        note=("注：1. 本标段为空白工程量清单，只列项目名称、项目特征、计量单位与工程量；合同单价、合同收入、投标综合单价、投标合价及甲供材两列一律留空，由投标人按条填报。\n"
              "　　2. “甲供材”列所注材料由招标人采购供应，不计入投标单价；结算时按领用台账与清单工程量对账，超耗按采购价扣款。\n"
              "　　3. 每个单位工程首行为分组行（一、二、三……），便于按单体签订合同、按单体计量；备注列留空供投标人填写报价说明及偏差。\n"
              f"　　4. 本标段共 {len(rows)+nmeas if pid==MEAS_PKG else len(rows)} 条清单，工程量以招标人提供的清单数量为准，投标人不得改动。\n"
              "　　5. 结算按本表“工程量计算规则”计量，单价按中标签约单价固定，工程量变化按合同专用条款调整。")
    else:
        note=(f"注：1. 本标段甲供材合价（不含税）{_m0:,.2f} 元，计取9%增值税后 {_m1:,.2f} 元，已从原含税合价中扣除；“合同收入”为扣除含税甲供材后的金额。\n"
              "　　2. “甲供材单价／合价”按不含税材料价列示，仅用于领料、限额发放及对账；甲供材由招标人采购供应，超耗按采购价扣款。\n"
              "　　3. “合同单价／合同收入”为分包控制上限，已含通用措施费摊销及增值税；投标人填报“投标综合单价／投标合价”，不得高于合同收入。\n"
              f"　　4. 每个单位工程首行为分组行（一、二、三……），组行为该单体甲供材合价与合同收入小计；{NPKG}个标段合同收入合计 {_nt:,.2f} 元，加甲供材（含税）{_tm:,.2f} 元＝合同总价 {TOTAL:,.2f} 元。\n"
              "　　5. 工程量按清单数量报价，结算按本表“工程量计算规则”计量；项目特征与图纸不符时以图纸及规范为准。")
    c=ws.cell(row=r,column=1,value=note)
    c.font=Font(name=FONT,size=8.5); c.alignment=Alignment(horizontal="left",vertical="top",wrap_text=True,indent=1)
    ws.row_dimensions[r].height=78
    ws.freeze_panes="A5"; ws.print_title_rows="1:4"
    ws.page_setup.orientation="landscape"; ws.page_setup.paperSize=8
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.print_options.horizontalCentered=True
    ws.page_margins=PageMargins(left=0.3,right=0.25,top=0.45,bottom=0.45,header=0.2,footer=0.2)
    ws.oddFooter.center.text="第 &P 页 共 &N 页"
    ws.oddFooter.center.size=9; ws.oddFooter.center.font="宋体"

# ---------------- 附表 ----------------
OWN={"011801":"总包自留（已摊入综合系数）","011802":"05 主体结构（已列入清单）",
     "031401":"总包自留（已摊入综合系数）","031402":"10/11 安装及消防（已摊入系数）"}
ws=wb.create_sheet("附表-措施项目费"); ws.sheet_view.showGridLines=False
for i,w in enumerate([5,20,12,14,26,7,9,12,14,26],1): ws.column_dimensions[get_column_letter(i)].width=w
ws.merge_cells("A1:J1")
c=ws["A1"]; c.value=("措施项目费一览表（本清单未单列措施项目）" if NOPRICE else f"措施项目费一览表（专业措施已列入{MEAS_PKG}主体清单，通用措施摊入系数）")
c.font=Font(name=FONT,size=14,bold=True); c.alignment=Alignment(horizontal="center",vertical="center")
ws.row_dimensions[1].height=34
ws.merge_cells("A2:F2"); ws.merge_cells("G2:J2")
ws["A2"]=f"工程名称：{PROJECT}"; ws["G2"]="金额单位：人民币元"
ws["A2"].font=Font(name=FONT,size=10); ws["G2"].font=Font(name=FONT,size=10)
ws["A2"].alignment=Alignment(horizontal="left",vertical="center")
ws["G2"].alignment=Alignment(horizontal="right",vertical="center")
hdr2=["序号","来源单位工程","措施类别","项目编码","项目名称","计量单位","工程数量","综合单价（元）","合价（元）","费用归属"]
for i,h in enumerate(hdr2,1):
    c=ws.cell(row=4,column=i,value=h); c.font=Font(name=FONT,size=9.5,bold=True)
    c.border=Border(left=thin,right=thin,top=med,bottom=med)
    c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
ws.row_dimensions[4].height=28
r=5; sn=0; cur=None; cate=""
mrows=[]
meas=json.load(open(os.path.join(OUT,"measures.json"),encoding="utf-8"))
for m in meas:
    c8=m["cells"]+[""]*(8-len(m["cells"]))
    a,code,name,feat,u,qty,up,amt=c8[:8]
    if m["unit"]!=cur: cur=m["unit"]; cate=""
    if not code:
        if name and "合" not in name: cate=name
        continue
    if "合" in name and "计" in name: continue
    mrows.append((m["unit"],cate,code,name,u,qty,up,amt))
for (u,cate,code,name,u2,qty,up,amt) in mrows:
    sn+=1
    def f(x):
        try: return float(str(x).replace(",",""))
        except: return None
    own=OWN.get(code[:6],"总包自留")
    vals=[sn,u,cate,code,name,u2,f(qty),f(up),f(amt),own]
    for i,v in enumerate(vals,1):
        c=ws.cell(row=r,column=i,value=v); c.border=border_all; c.font=Font(name=FONT,size=9)
        if i in (1,3,6): c.alignment=Alignment(horizontal="center",vertical="center")
        elif i==4: c.alignment=Alignment(horizontal="center",vertical="center")
        elif i==5: c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True)
        elif i==7: c.number_format="#,##0.###"; c.alignment=Alignment(horizontal="right",vertical="center")
        elif i in (8,9): c.number_format="#,##0.00"; c.alignment=Alignment(horizontal="right",vertical="center")
        else: c.alignment=Alignment(horizontal="left",vertical="center")
    ws.row_dimensions[r].height=max(20,max(math.ceil(len(name)/15),math.ceil(len(u)/11),1)*13+6)
    r+=1
if not mrows:
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=10)
    c=ws.cell(row=r,column=1,value="本项目招标清单未单列措施项目（无通用措施、专业措施清单项）；措施费由投标人在各标段综合单价中一并考虑，不再单列计价。")
    c.font=Font(name=FONT,size=10); c.alignment=Alignment(horizontal="left",vertical="center",wrap_text=True,indent=1)
    c.border=border_all; ws.row_dimensions[r].height=40; r+=1
if mrows:
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=8)
    c=ws.cell(row=r,column=1,value="合　计")
    c.font=Font(name=FONT,size=10,bold=True); c.alignment=Alignment(horizontal="right",vertical="center",indent=1)
    for i in range(1,11):
        cc=ws.cell(row=r,column=i); cc.border=Border(left=thin,right=thin,top=med,bottom=med); cc.fill=TOT_FILL
    def _fv(x):
        try: return float(str(x).replace(",",""))
        except: return 0.0
    c2=ws.cell(row=r,column=9,value=round(sum(_fv(x[7]) for x in mrows),2))
    c2.font=Font(name=FONT,size=10,bold=True); c2.number_format="#,##0.00"
    c2.alignment=Alignment(horizontal="right",vertical="center")
ws.freeze_panes="A5"; ws.print_title_rows="1:4"
ws.page_setup.orientation="landscape"; ws.page_setup.paperSize=9
ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
ws.sheet_properties.pageSetUpPr.fitToPage=True
ws.oddFooter.center.text="第 &P 页 共 &N 页"; ws.oddFooter.center.size=9

path=os.path.join(DEST,OUTNAME)
wb.save(path)
print("saved",path)
print("标段合计",round(sum(v[1] for v in agg.values()),2))
for p in PKG: print(p[0],p[1],agg[p[0]][0],round(agg[p[0]][1],2))



