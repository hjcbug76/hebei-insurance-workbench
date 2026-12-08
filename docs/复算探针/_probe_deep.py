# -*- coding: utf-8 -*-
"""探查：平台运行表公司关键指标 + 分车型立方体结构（openpyxl，无 pandas）"""
import glob, os, sys
import openpyxl

BASE = r"D:\河北财险行业分析工作台\数据\202610"
PLAT = glob.glob(os.path.join(BASE, "*平台运行情况*.xlsx"))[0]
print("PLATFORM:", os.path.basename(PLAT))

wb = openpyxl.load_workbook(PLAT, data_only=True, read_only=True)
print("SHEETS:", wb.sheetnames)

def s(v):
    return "" if v is None else str(v).strip()
def n(v):
    try:
        f = float(v)
        return None if f != f else f
    except (TypeError, ValueError):
        return None

# 公司地市 sheet 列位（来自 claims_data.py）
COL = {
    "交强险": dict(company=1, policies=7, premium=17, earned=21, report=24,
                 register=25, cancel=26, close=27, zero=30, paid=31,
                 pending_cnt=32, pending_amt=33, case_avg=34, freq=35,
                 simple=36, pending_earned=38, paid_earned=40, mature=42,
                 days_total=43, days_avg=44, small=29),
    "商业险": dict(company=1, policies=7, premium=20, earned=24, report=27,
                 register=28, cancel=29, close=30, zero=34, paid=35,
                 pending_cnt=36, pending_amt=37, case_avg=38, freq=39,
                 simple=40, pending_earned=42, paid_earned=44, mature=46,
                 days_total=47, days_avg=48, small_wan=32, small_wu=33),
}
TARGETS = ["国寿财险", "人保财险", "太保产险", "平安产险", "中华财险", "太平财险"]

def find_seg(rows, c):
    """返回 [(段名, {公司:行号}, 合计行号)]"""
    segs, cur, total = [], {}, None
    for i, row in enumerate(rows):
        if i < 4:
            continue
        head = s(row[0]) if len(row) > 0 else ""
        comp = s(row[c["company"]]) if len(row) > c["company"] else ""
        if "合计" in head:
            segs.append((head.replace("合计", "").strip(), cur, total))
            cur, total = {}, i
        elif comp:
            cur[comp] = i
    return segs

for kind, sheet in [("交强险", "公司地市--交强险"), ("商业险", "公司地市--商业险")]:
    print(f"\n===== {kind} | {sheet} =====")
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    c = COL[kind]
    segs = find_seg(rows, c)
    print("段:", [(nm, len(cm), tt) for nm, cm, tt in segs])
    # 打印表头前4行前50列，核对列位
    for r in range(min(4, len(rows))):
        hdr = [f"{j}:{s(rows[r][j])[:10]}" for j in range(0, min(50, len(rows[r]))) if s(rows[r][j])]
        print(f"  表头行{r}:", " | ".join(hdr))
    # 全省段（第一段）合计行：从 segs 找不到时，全省合计行通常在公司行之前的行
    nm, cm, tt = segs[0]
    print(f"  --全省段[{nm}] 公司数={len(cm)} 段内合计行={tt}--")
    # 找全省合计行：第4行之前的含'合计'行
    if tt is None:
        for i in range(0, min(4, len(rows))):
            if "合计" in s(rows[i][0]):
                tt = i
                break
    if tt is None:
        # 用公司行之外、含'全省'或合计的单元格
        for i, row in enumerate(rows):
            head = s(row[0]) if row else ""
            if "合计" in head and i < 4:
                tt = i
    print(f"  采用合计行={tt}")
    keys = ["premium", "earned", "paid", "pending_amt", "case_avg", "freq",
            "simple", "mature", "close", "report", "zero", "days_avg", "policies"]
    print("  company | " + " | ".join(keys))
    for company in ["合计"] + TARGETS:
        i = tt if company == "合计" else cm.get(company)
        if i is None:
            print(f"  {company}: 未找到")
            continue
        vals = [n(rows[i][c[k]]) for k in keys]
        print(f"  {company} | " + " | ".join("" if v is None else f"{v:.4g}" for v in vals))

# 分车型表结构
print("\n\n========== 分车型立方体结构 ==========")
FEN = os.path.join(BASE, "分车型", "解包")
for fn in sorted(os.listdir(FEN)):
    if not fn.endswith(".xlsx"):
        continue
    fp = os.path.join(FEN, fn)
    w = openpyxl.load_workbook(fp, data_only=True, read_only=True)
    ws = w[w.sheetnames[0]]
    it = ws.iter_rows(values_only=True)
    hdr = next(it, None)
    r1 = next(it, None)
    cols = [s(x) for x in hdr] if hdr else []
    print(f"\n--{fn} sheet={w.sheetnames[0]} 列数={len(cols)}--")
    print("  列头:", " | ".join(f"{j}:{x}" for j, x in enumerate(cols)))
    if r1:
        print("  首行:", " | ".join(f"{j}:{s(x)[:14]}" for j, x in enumerate(r1)))
    w.close()
wb.close()
