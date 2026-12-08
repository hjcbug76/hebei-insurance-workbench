# -*- coding: utf-8 -*-
"""
生成《利润分析_大类表_模板.xlsx》
可重复运行；会读取 数据/202610/C1...xlsx 自动填入我司样本行（若源文件不存在则留空）。
口径依据：银保监会令2021年第11号《保险公司非寿险业务准备金管理办法》、
《保险公司偿付能力监管规则第18号：偿付能力报告》综合赔付率/费用率/成本率定义。
"""
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE = r"D:\河北财险行业分析工作台"
OUT = os.path.join(BASE, "利润分析", "利润分析_大类表_模板.xlsx")
C1 = os.path.join(BASE, "数据", "202610", "C1河北省财产险公司分险种业务月度报表202610.xlsx")

# ---------- 样式 ----------
NAVY = "1F3864"
BLUE = "2E5C8A"
LIGHT = "DCE6F1"
YELLOW = "FFF2CC"
GREEN = "E2EFDA"
GREY = "F2F2F2"
WHITE = "FFFFFF"
THIN = Side(style="thin", color="B4C6E7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def title(ws, text, end_col, row=1):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end_col)
    c = ws.cell(row, 1, text)
    c.font = Font(name="微软雅黑", size=13, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 26

def note(ws, text, end_col, row=2):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end_col)
    c = ws.cell(row, 1, text)
    c.font = Font(name="微软雅黑", size=9, color="7F6000")
    c.fill = PatternFill("solid", fgColor=YELLOW)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32

def header(ws, row, headers, fills):
    for i, (h, f) in enumerate(zip(headers, fills), start=1):
        c = ws.cell(row, i, h)
        c.font = Font(name="微软雅黑", size=9, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=f)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 42

def body(ws, row, col, val, fill=None, fmt=None, bold=False):
    c = ws.cell(row, col, val)
    c.font = Font(name="微软雅黑", size=9, bold=bold)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        c.number_format = fmt
    return c

# ---------- 大类表字段定义 ----------
# (字段, 宽度, 分组)
FIELDS = [
    ("期号", 10, "维度"),
    ("主体", 26, "维度"),
    ("险种大类", 18, "维度"),
    ("本期保费(万)", 14, "保费"),
    ("累计保费(万)", 14, "保费"),
    ("保费同比(%)", 12, "保费"),
    ("市场份额(%)", 12, "保费"),
    ("保险金额(万)", 15, "保费"),
    ("保单件数", 12, "保费"),
    ("赔案件数", 12, "赔付"),
    ("累计赔款(万)", 14, "赔付"),
    ("简单赔付率(%)", 13, "赔付"),
    ("手续费及佣金(万)", 16, "费用"),
    ("业务及管理费(万)", 16, "费用"),
    ("分保费用支出(万)", 16, "费用"),
    ("摊回分保费用(万)", 16, "费用"),
    ("综合费用率(%)", 14, "费用算"),
    ("未到期责任准备金(万)", 18, "准备金"),
    ("保费不足准备金(万)", 18, "准备金"),
    ("已报案未决(万)", 16, "准备金"),
    ("IBNR(万)", 14, "准备金"),
    ("理赔费用准备金(万)", 18, "准备金"),
    ("未决准备金合计(万)", 18, "准备金算"),
    ("准备金变动额(万)", 16, "准备金"),
    ("IBNR占未决比(%)", 16, "准备金算"),
    ("未决/已赚保费(%)", 17, "准备金算"),
    ("已赚保费(万)", 14, "需补"),
    ("综合赔付率(%)", 14, "利润算"),
    ("综合成本率(%)", 14, "利润算"),
    ("承保利润(万)", 14, "利润算"),
    ("数据来源", 16, "标记"),
    ("备注", 30, "标记"),
]
GROUP_COLOR = {"维度": "404040", "保费": BLUE, "赔付": "C55A11", "费用": "7030A0",
               "费用算": "7030A0", "准备金": "BF8F00", "准备金算": "BF8F00",
               "利润算": "548235", "需补": "7030A0", "标记": "808080"}

# C1 列索引: 0本期 1累计 2同比 3份额 4保额 5案件数 6赔款 7赔付率
C1_SPEC = {
    "车险合计": dict(cur=9, acc=10, yoy=11, share=12, sumins=13, cases=14, paid=15, lr=16),
    "车险交强险": dict(cur=17, acc=18, yoy=19, share=20, sumins=21, cases=23, paid=24, lr=25),
    "车险商业险": dict(cur=26, acc=27, yoy=28, share=29, sumins=30, cases=32, paid=33, lr=34),
    "农业险": dict(cur=35, acc=36, yoy=37, share=42, sumins=43, cases=None, paid=44, lr=45),
    "非农非车合计": dict(cur=109, acc=110, yoy=111, share=112, sumins=113, cases=None, paid=114, lr=115),
    "总计": dict(cur=1, acc=2, yoy=4, share=5, sumins=6, cases=None, paid=7, lr=8),
}

def read_c1_sample():
    if not os.path.exists(C1):
        return {}
    wb = load_workbook(C1, read_only=True, data_only=True)
    ws = wb["财产险分险种业务统计月度报表-公司"]
    rows = list(ws.iter_rows(min_row=1, max_row=51, values_only=True))
    data = {}
    for r in rows[3:]:
        if r[0] and "中国人寿财产保险" in str(r[0]):
            for k, spec in C1_SPEC.items():
                def g(key):
                    if spec.get(key) is None:
                        return None
                    v = r[spec[key]]
                    try:
                        return float(v)
                    except (TypeError, ValueError):
                        return None
                data[k] = dict(cur=g("cur"), acc=g("acc"), yoy=g("yoy"), share=g("share"),
                               sumins=g("sumins"), cases=g("cases"), paid=g("paid"), lr=g("lr"))
            break
    wb.close()
    return data

def fnum(v):
    return None if v is None else round(v, 2)

wb = Workbook()

# ================= Sheet 1: 大类表 =================
ws = wb.active
ws.title = "01_大类表"
n = len(FIELDS)
title(ws, "财险利润分析 · 险种大类标准表（费用 / 赔付 / 准备金 三块合一）", n)
note(ws, "黄色列＝需从财务/精算系统补录；浅蓝列＝行协C1已有；绿色列＝自动计算。C1口径「简单赔付率」不等于偿二代「综合赔付率」，两者不可混用（见 06_口径与资料）。样本＝202610 国寿财险河北省分公司，金额单位：万元。", n)
header(ws, 3, [x[0] for x in FIELDS], [GROUP_COLOR[x[2]] for x in FIELDS])
for i, (_, w, _) in enumerate(FIELDS, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

sample = read_c1_sample()
order = ["总计", "车险合计", "车险交强险", "车险商业险", "农业险", "非农非车合计"]
row = 4
for cat in order:
    d = sample.get(cat, {})
    vals = ["202610", "国寿财险河北省分公司", cat,
            fnum(d.get("cur")), fnum(d.get("acc")), fnum(d.get("yoy")), fnum(d.get("share")),
            fnum(d.get("sumins")), None, fnum(d.get("cases")),
            fnum(d.get("paid")), fnum(d.get("lr"))]
    # 费用4列 + 综合费用率公式
    vals += [None, None, None, None,
             f"=IFERROR((M{row}+N{row}+O{row}-P{row})/AA{row}*100,\"\")"]
    # 准备金5个原生列 + 4个公式
    # R=未到期18 S=保费不足19 T=已报案未决20 U=IBNR21 V=理赔费用22
    # W=未决赔款准备金合计23(=T+U+V，不含未到期) X=变动额24 Y=IBNR占未决25 Z=未决/已赚26
    vals += [None, None, None, None, None,
             f"=IFERROR(SUM(T{row}:V{row}),\"\")",
             None,
             f"=IFERROR(U{row}/W{row}*100,\"\")",
             f"=IFERROR(W{row}/AA{row}*100,\"\")"]
    # 已赚保费(27)、综合赔付率(28)、综合成本率(29)、承保利润(30)
    # K=累计赔款11 X=准备金变动额24 AA=已赚保费27 AB=综合赔付率28 AC=综合成本率29
    vals += [None,
             f"=IFERROR((K{row}+X{row})/AA{row}*100,\"\")",
             f"=IFERROR(Q{row}+AB{row},\"\")",
             f"=IFERROR(AA{row}*(100-AC{row})/100,\"\")"]
    vals += ["行协C1(保费/赔付)＋财务/精算(费用/准备金)", "样本行：保费与赔付来自C1，费用与准备金留空待补"]
    for ci, v in enumerate(vals, start=1):
        grp = FIELDS[ci-1][2]
        fill = LIGHT if grp in ("保费", "赔付") else (YELLOW if grp in ("费用", "准备金", "需补") else (GREEN if "算" in grp else GREY))
        if grp == "维度":
            fill = "D9D9D9"
        fmt = "#,##0.00" if "(万)" in FIELDS[ci-1][0] or "(%)" in FIELDS[ci-1][0] else None
        body(ws, row, ci, v, fill, fmt, bold=(grp == "维度"))
    ws.row_dimensions[row].height = 22
    row += 1

# 预留空行
for _ in range(20):
    for ci in range(1, n+1):
        grp = FIELDS[ci-1][2]
        fill = YELLOW if grp in ("费用", "准备金", "需补") else (GREEN if "算" in grp else WHITE)
        body(ws, row, ci, None, fill)
    row += 1

ws.freeze_panes = "D4"
ws.auto_filter.ref = f"A3:{get_column_letter(n)}{row-1}"

# ================= Sheet 2: 险种大类映射 =================
ws2 = wb.create_sheet("02_险种大类映射")
title(ws2, "行协 C1 险种 → 利润分析大类 映射（C1 共 320 列）", 5)
note(ws2, "C1 表头为两级合并单元格。本表把 320 列归并为利润分析用的大类，便于按大类抽取。子项可继续下钻，但汇总时以「大类」为准，避免重复计数。", 5)
header(ws2, 3, ["利润分析大类", "C1 原列名（大类）", "C1 列区间(0基)", "字段模板", "说明"],
       [BLUE, BLUE, "808080", "C55A11", "808080"])
mapping = [
    ("车险合计", "车险业务合计", "9–16", "本期/累计保费、同比、份额、保额、赔案件数、赔款、简单赔付率", "交强险+商业险，勿与子项相加"),
    ("车险交强险", "车险业务交强险", "17–25", "同上＋保单件数", "强制险，赔付率高属正常"),
    ("车险商业险", "车险业务商业险", "26–34", "同上＋保单件数", "车险利润主来源"),
    ("农业险", "农业险", "35–45", "本期/累计保费、同比、份额、保额、赔款、简单赔付率", "政策性为主，注意补贴到帐节奏"),
    ("农业险-种植", "农业保险-种植险", "46–66", "中央政策性/地方政策性/商业性 各7列", "二级下钻"),
    ("农业险-养殖", "农业保险-养殖险", "67–87", "同上", "二级下钻"),
    ("农业险-林业", "农业保险-林业险", "88–108", "同上", "二级下钻"),
    ("非农非车合计", "非农非车险合计", "109–115", "本期/累计保费、同比、份额、保额、赔款、简单赔付率", "企财+家财+货运+...等汇总"),
    ("企财险", "非农非车险(企财险)", "116–124", "7列", "大额赔案敏感，IBNR 需单列"),
    ("家财险", "非农非车险(家财险)", "125–133", "7列", "含农房保险需单独看"),
    ("货运险", "非农非车险(货运险)", "143–151", "7列", "短尾，IBNR 占比低"),
    ("船舶险", "非农非车险(船舶险)", "152–160", "7列", "大额低频"),
    ("工程险", "非农非车险(工程险)", "161–169", "7列", "长尾，IBNR 占比高"),
    ("责任险", "非农非车险(责任险)", "170–178", "7列", "长尾，重点 IBNR 类别"),
    ("责任险-安责/雇主/公众/校方/医疗/环境/其他", "对应7个子项", "179–241", "各7列", "安责险单列（现有专题）"),
    ("短期意外险", "非农非车险(短期意外险)", "242–250", "7列", "短尾"),
    ("短期健康险", "非农非车险(短期健康险)", "251–259", "7列", "政策/商业/互联网 三子项 260–271"),
    ("信用保险", "非农非车险(信用保险)", "272–280", "7列", "宏观敏感"),
    ("保证保险", "非农非车险(保证保险)", "281–289", "7列", "融资性290–298 / 非融资性297–303 / 其他304–310"),
    ("特殊风险含其他", "特殊风险含其他险种", "311–319", "7列", "兜底类"),
    ("总计", "总计", "1–8", "本期/累计保费、应收、同比、份额、保额、累计赔款、简单赔付率", "全口径，唯一权威汇总"),
]
for r_idx, m in enumerate(mapping, start=4):
    for c_idx, v in enumerate(m, start=1):
        body(ws2, r_idx, c_idx, v, WHITE if r_idx % 2 else GREY)
    ws2.row_dimensions[r_idx].height = 20
for col, w in zip("ABCDE", [26, 34, 14, 46, 40]):
    ws2.column_dimensions[col].width = w
ws2.freeze_panes = "A4"

# ================= Sheet 3: IBNR 流量三角 =================
ws3 = wb.create_sheet("03_IBNR流量三角")
title(ws3, "IBNR 计算底稿 · 累计已报案赔款流量三角（链梯法 / B-F 法）", 11)
note(ws3, "行＝事故年，列＝进展年(12/24/36…个月)。蓝格＝录入累计已报案赔款；黄格＝计算。至少两种方法评估并披露选择过程（管理办法第十五条+准备金进展报告要求）。下表为空白模板，填入本机构历史数据后自动出 LDF 与 IBNR。", 11)
header(ws3, 3, ["事故年", "12月", "24月", "36月", "48月", "60月", "72月", "84月", "LDF(至终极)", "终极赔款(万)", "IBNR(万)"],
       ["404040", BLUE, BLUE, BLUE, BLUE, BLUE, BLUE, BLUE, "BF8F00", "548235", "548235"])
years = list(range(2019, 2027))  # row4..row11；row11(2026)为未发展年
# 每个事故年"最新可填列"：2019→8(H)，2020→7(G)，…，2025→2(B)，2026→无
latest_col = {4: 8, 5: 7, 6: 6, 7: 5, 8: 4, 9: 3, 10: 2, 11: 1}
# 每行 LDF（从该事故年最新发展列到终极）= 后续各列进展因子连乘
ldf_formula = {
    4: '=1', 5: '=IFERROR(H12,"")', 6: '=IFERROR(G12*H12,"")',
    7: '=IFERROR(F12*G12*H12,"")', 8: '=IFERROR(E12*F12*G12*H12,"")',
    9: '=IFERROR(D12*E12*F12*G12*H12,"")',
    10: '=IFERROR(C12*D12*E12*F12*G12*H12,"")',
    11: '=IFERROR(B12*C12*D12*E12*F12*G12*H12,"")',  # 2026无12月数据：从B列(12月)起连乘
}
for r_idx, yr in enumerate(years, start=4):
    body(ws3, r_idx, 1, yr, "D9D9D9", bold=True)
    lc = latest_col[r_idx]
    for c in range(2, 9):
        fill = LIGHT if c <= lc else GREY   # 对角线右上为空（未发生）
        body(ws3, r_idx, c, None, fill, "#,##0.00")
    body(ws3, r_idx, 9, ldf_formula[r_idx], YELLOW, "0.0000")
    # 终极赔款 = 该事故年最新累计赔款 × LDF
    if lc >= 2:
        L = get_column_letter(lc)
        body(ws3, r_idx, 10, f'=IFERROR({L}{r_idx}*I{r_idx},"")', GREEN, "#,##0.00")
        body(ws3, r_idx, 11, f'=IFERROR(J{r_idx}-{L}{r_idx},"")', GREEN, "#,##0.00")
    else:
        body(ws3, r_idx, 10, None, GREEN, "#,##0.00")
        body(ws3, r_idx, 11, None, GREEN, "#,##0.00")
# 进展因子行：f_j = 同一事故年 相邻发展列 的比值平均（B→C, C→D, … G→H）
body(ws3, 12, 1, "进展因子", "D9D9D9", bold=True)
body(ws3, 12, 2, "—", "FFF2CC")
for c in range(3, 9):
    cur = get_column_letter(c)
    prev = get_column_letter(c - 1)
    terms = ",".join(f'IFERROR({cur}{rr}/{prev}{rr},"")' for rr in range(4, 12))
    body(ws3, 12, c, f'=IFERROR(AVERAGE({terms}),"")', "FFF2CC", "0.0000")
body(ws3, 12, 9, '=IFERROR(PRODUCT(C12:H12),"")', "FFF2CC", "0.0000")
body(ws3, 12, 10, "12月→终极累计因子", "FFF2CC")
# B-F 法区
body(ws3, 14, 1, "B-F法参数", "D9D9D9", bold=True)
for r_idx, (lab, val) in enumerate([
    ("已赚保费(万)", None), ("预期赔付率ELR(%)", None), ("预期赔款(万)", '=IFERROR(B15*B16/100,"")'),
    ("已报案赔款(万)", None), ("LDF(填对应事故年I列)", '=I10'),
    ("B-F终极赔款(万)", '=IFERROR(B18+B17*(1-1/B19),"")'),
    ("B-F法 IBNR(万)", '=IFERROR(B20-B18,"")'),
], start=15):
    body(ws3, r_idx, 1, lab, "D9D9D9")
    body(ws3, r_idx, 2, val, YELLOW if val is None else GREEN, "#,##0.00")

# ---- 新准则 LIC 桥接与回溯偏差率（2026 年报切换用）----
title(ws3, "新准则 LIC 桥接与回溯偏差率（2026 年报切换用）", 11, row=23)
note(ws3, "依据财会〔2020〕20号第28/31/33条。黄格＝从年报附注录入，绿格＝自动计算。本表符号：负数=释放/有利；各公司列报方向可能相反，引用前须按附注统一。", 11, row=24)
lic_rows = [
    (25, "期初 LIC 余额(万)", None, "上一报表日冻结的账面值，不是历史估损最大值", GREEN),
    (26, "＋当期新增已发生赔款及费用(万)", None, "今年新出险的赔案，不属于往年发展", GREEN),
    (27, "－当期实际支付赔款及费用(万)", None, "支付是负债结算，此处填正数、公式加回", GREEN),
    (28, "－当期保险合同金融变动额(万)", None, "折现展开等，此处填正数、公式扣减", GREEN),
    (29, "期末 LIC 余额(万)", None, "当期最佳估计现值＋非金融风险调整RA", GREEN),
    (30, "＝履约现金流量变动(万)", '=IFERROR(C29-C25-C26+C27-C28,"")', "期末−期初−新增+支付−金融变动；负=释放", GREEN),
    (31, "往年变动÷期初余额 回溯偏差率(%)", '=IFERROR(C30/C25*100,"")', "对应监管回溯偏差率方向；≤−5%为审慎区间", GREEN),
    (32, "判读", '=IF(C30="","",IF(C30<0,"负=有利进展/准备金释放",IF(C30>0,"正=不利进展/估计增提","持平")))',
     "连续两期为负→前期多提；连续为正→前期少提或赔付恶化", GREEN),
]
for r_idx, lab, val, desc, _ in lic_rows:
    body(ws3, r_idx, 1, lab, "D9D9D9", bold=(r_idx in (30, 31)))
    ws3.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=2)
    body(ws3, r_idx, 3, val, YELLOW if val is None else GREEN, "#,##0.00" if r_idx != 32 else "General")
    body(ws3, r_idx, 4, desc, WHITE)
    ws3.merge_cells(start_row=r_idx, start_column=4, end_row=r_idx, end_column=11)
ws3.row_dimensions[24].height = 30

for col, w in zip("ABCDEFGHIJK", [12, 13, 13, 13, 13, 13, 13, 13, 16, 16, 16]):
    ws3.column_dimensions[col].width = w
ws3.freeze_panes = "B4"

# ================= Sheet 4: 趋势回测 =================
ws4 = wb.create_sheet("04_趋势与回测")
title(ws4, "趋势预测 · 方向判断 · 实际回测（逐期累积）", 15)
note(ws4, "每期填一行实际值；「预测值」由上期基于趋势给出；偏差率＝(实际−预测)/预测。偏差连续超阈值(建议±5%)时修正假设，并把修正写入 05_策略修正日志。此表是「慢慢修正学习」的载体。", 15)
h4 = ["期号", "险种大类", "累计保费(万)", "保费同比(%)", "累计赔款(万)", "简单赔付率(%)",
      "综合费用率(%)", "综合成本率(%)", "承保利润(万)", "IBNR占未决比(%)",
      "上期预测成本率(%)", "实际成本率(%)", "偏差率(%)", "方向预判", "实际方向/命中"]
header(ws4, 3, h4, [BLUE]*10 + ["BF8F00"]*5)
for col, w in zip("ABCDEFGHIJKLMNO", [10, 18, 14, 12, 14, 13, 13, 13, 14, 16, 16, 14, 12, 14, 18]):
    ws4.column_dimensions[col].width = w
for r in range(4, 34):
    for c in range(1, 16):
        body(ws4, r, c, None, YELLOW if c in (11, 14) else (GREEN if c in (13, 15) else WHITE))
ws4.freeze_panes = "C4"

# ================= Sheet 5: 行业基准 =================
ws5 = wb.create_sheet("05_行业基准")
title(ws5, "行业基准锚点（用于判断本机构准备金是否偏离行业）", 6)
note(ws5, "来源为公开行业研究（13精/百科转载）与监管规则，仅作趋势锚点，非监管口径正式统计。填本项目实际值后对比：IBNR占未决比显著低于行业→关注准备金计提是否偏松。", 6)
header(ws5, 3, ["指标", "2010", "2022", "2024", "2025", "口径/来源"],
       [BLUE, BLUE, BLUE, BLUE, BLUE, "808080"])
bench = [
    ("IBNR占未决赔款准备金比重(%)", 15.4, 39.4, 37.5, 39.3, "13精行业测算；加权平均，2025简单平均48.5%、中位数45.6%"),
    ("未决赔款准备金/已赚保费(%)", None, None, 44.1, 46.2, "13精行业测算；TOP3 2025=46.0%，中小=46.7%"),
    ("人保财险 IBNR占比(%)", None, None, 35.3, 37.5, "2025同比+2.2pp"),
    ("平安产险 IBNR占比(%)", None, None, 39.9, 43.1, "2025同比+3.2pp，头部最高"),
    ("太保财险 IBNR占比(%)", None, None, 35.8, 32.9, "2025同比−2.9pp"),
    ("IBNR税前扣除上限", None, None, "当年实际赔款支出×8%", "同口径", "财税规定；基数=赔付支出−摊回+分保赔付"),
    ("准备金回溯偏差率监管阈值", None, None, "≤−5%", "同口径", "2023年偿付能力规则优化：连续两期均值≤−5%可享最低资本95%"),
]
for r_idx, b in enumerate(bench, start=4):
    for c_idx, v in enumerate(b, start=1):
        body(ws5, r_idx, c_idx, v, WHITE if r_idx % 2 else GREY)
    ws5.row_dimensions[r_idx].height = 26
for col, w in zip("ABCDEF", [34, 12, 12, 22, 14, 60]):
    ws5.column_dimensions[col].width = w

# ================= Sheet 6: 口径与资料索引 =================
ws6 = wb.create_sheet("06_口径与资料")
title(ws6, "口径定义 · 权威资料索引（含原文链接）", 4)
note(ws6, "本页是大类表的「说明书」。任何金额化结论须标明来源表与口径，禁止将 C1 简单赔付率与偿二代综合赔付率相加或互替。", 4)
header(ws6, 3, ["条目", "定义/要点", "出处", "链接"], [BLUE, "808080", "C55A11", "548235"])
refs = [
    ("未决赔款准备金", "已发生但尚未最终结案的损失准备金＝已报案未决＋IBNR＋理赔费用准备金", "管理办法 第十一条", "https://www.gov.cn/zhengce/2021-10/27/content_5725806.htm"),
    ("IBNR 四种情形", "已发生未报案；已报案未立案；已立案估损不足；已赔付可能再索赔", "管理办法 第十四条", "https://www.gov.cn/zhengce/zhengceku/2021-10/29/content_5647603.htm"),
    ("IBNR 计提方法", "链梯法、案均赔款法、准备金进展法、B-F法、赔付率法；至少两种方法谨慎评估", "管理办法 第十五条", "https://www.gov.cn/zhengce/2021-10/27/content_5725806.htm"),
    ("风险边际与折现", "各项非寿险准备金应包含风险边际并考虑货币时间价值", "管理办法 第十八条", "https://www.gov.cn/zhengce/2021-10/27/content_5725806.htm"),
    ("综合赔付率", "(赔付支出＋未决赔款准备金变动额−摊回赔付支出)÷(自留保费−未到期责任准备金变动额)", "偿二代规则18号 第二十七条", "https://www.nfra.gov.cn/chinese/docfile/2022/63bd2553dbe24d8a95ccd98afcdb1efa.pdf"),
    ("综合费用率", "(业务及管理费＋手续费及佣金＋分保费用支出−摊回分保费用)÷(自留保费−未到期责任准备金变动额)", "偿二代规则18号 第二十七条", "https://www.nfra.gov.cn/chinese/docfile/2022/63bd2553dbe24d8a95ccd98afcdb1efa.pdf"),
    ("综合成本率", "综合赔付率＋综合费用率；<100% 承保盈利，>100% 承保亏损", "偿二代规则18号 第二十七条", "https://www.nfra.gov.cn/chinese/docfile/2022/63bd2553dbe24d8a95ccd98afcdb1efa.pdf"),
    ("承保利润", "已赚保费×(1−综合成本率)；分公司口径须明确再保/分摊处理", "行业通行口径", "http://www.shxsj.com/uploadfile/2016pingjifangfa/201611.pdf"),
    ("保费不足准备金", "未到期责任准备金评估中做保费充足性测试，不足部分单独提取", "管理办法 第十条", "https://www.gov.cn/zhengce/2021-10/27/content_5725806.htm"),
    ("准备金计量基础", "以最终赔付合理估计金额为基础，考虑边际；每年终了做充足性测试", "保险合同相关会计处理规定 / 准则25号", "https://www.gov.cn/govweb/gzdt/att/att/site1/20091230/00123f3eabca0ca50c1701.pdf"),
    ("流量三角强制要求", "车险业务及单个险种再保前未决>2亿的非车险，必须建已报案赔款和件数流量三角", "准备金评估规范", "https://baike.baidu.com/view/1479044.htm"),
    ("B-F 法公式", "BF = L + ELR×Exposure×(1−1/LDF)，即已报案赔款＋预期赔款×未报告比例", "Bornhuetter & Ferguson (1972)", "https://en.wikipedia.org/wiki/Bornhuetter%E2%80%93Ferguson_method"),
    ("链梯法局限", "对观察值变化敏感；需考虑通胀、理赔政策与法律变化；可用改进链梯/伦敦链", "MBA智库百科", "https://wiki.mbalib.com/zh-tw/未決賠款準備金"),
    ("行业 IBNR 数据", "2025年行业 IBNR≈2853亿、占未决39.3%；2010=15.4%→2022=39.4%", "13精（媒体转载）", "https://cj.sina.cn/articles/view/6363707782/17b4e798602701oaoi"),
    ("口径警示", "C1「简单赔付率」=累计赔款/累计保费，非已赚保费口径；不可与综合赔付率互换", "本项目交接说明 4.x", "D:\\河北财险行业分析工作台\\项目交接说明.md"),
]
for r_idx, r in enumerate(refs, start=4):
    for c_idx, v in enumerate(r, start=1):
        body(ws6, r_idx, c_idx, v, WHITE if r_idx % 2 else GREY)
    ws6.row_dimensions[r_idx].height = 30
for col, w in zip("ABCD", [26, 66, 30, 68]):
    ws6.column_dimensions[col].width = w

wb.save(OUT)
print("SAVED:", OUT)
print("sheets:", wb.sheetnames)
print("sample rows:", len(sample))
