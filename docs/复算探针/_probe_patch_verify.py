# AI生成
# -*- coding: utf-8 -*-
"""按公司汇总分车型解包表，回源核验补丁 v2 的件数/结案件数。"""
import openpyxl, os
from collections import defaultdict

ROOT = r"D:\河北财险行业分析工作台\数据\202610\分车型\解包"

def agg(fn, channel_filter=None):
    p = os.path.join(ROOT, fn)
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    ws = wb["分地市全量(分公司)"]
    d = defaultdict(lambda: [0.0, 0.0])
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i < 2:
            continue
        comp = row[3]
        ch = row[6]
        if comp is None:
            continue
        if channel_filter and ch != channel_filter:
            continue
        pol = row[7] or 0
        clm = row[19] or 0
        try:
            d[str(comp)][0] += float(pol)
            d[str(comp)][1] += float(clm)
        except Exception:
            pass
    wb.close()
    return d

print("=" * 78)
print("商业 · 渠道=专业代理业务 · 按公司（累计保单数 / 结案件数 / 结案强度）")
d1 = agg("全量_投保分地市商业.xlsx", "专业代理业务")
tot = [0, 0]
for comp, (pol, clm) in sorted(d1.items(), key=lambda x: -x[1][0]):
    if pol <= 0:
        continue
    tot[0] += pol; tot[1] += clm
    print(f"{comp:>6}  保单 {pol:>10,.0f}   结案 {clm:>9,.0f}   强度 {clm/pol*100:>6.2f}%")
print(f"合计    保单 {tot[0]:>10,.0f}   结案 {tot[1]:>9,.0f}")

print()
print("=" * 78)
print("交强 · 全渠道 · 按公司（累计签单件数 / 结案件数 / 结案强度）")
d2 = agg("全量_投保分地市交强.xlsx")
tot2 = [0, 0]
for comp, (pol, clm) in sorted(d2.items(), key=lambda x: -x[1][0]):
    if pol <= 0:
        continue
    tot2[0] += pol; tot2[1] += clm
    print(f"{comp:>6}  签单 {pol:>12,.0f}   结案 {clm:>10,.0f}   强度 {clm/pol*100:>6.2f}%")
print(f"合计    签单 {tot2[0]:>12,.0f}   结案 {tot2[1]:>10,.0f}   强度 {tot2[1]/tot2[0]*100:.2f}%")