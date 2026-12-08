# AI生成
# -*- coding: utf-8 -*-
"""核验起保口径交强表：确认补丁 v2 的四数用的是投保口径还是起保口径。"""
import openpyxl, os
from collections import defaultdict

ROOT = r"D:\河北财险行业分析工作台\数据\202610\分车型\解包"
p = os.path.join(ROOT, "全量_起保分地市交强.xlsx")

wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
ws = wb["分地市全量(分公司)"]
d = defaultdict(lambda: [0.0, 0.0])
for i, row in enumerate(ws.iter_rows(values_only=True)):
    if i < 2:
        continue
    comp = row[3]
    if comp is None:
        continue
    try:
        d[str(comp)][0] += float(row[7] or 0)
        d[str(comp)][1] += float(row[19] or 0)
    except Exception:
        pass
wb.close()

print("起保口径 · 交强 · 全渠道")
tot = [0, 0]
for comp, (pol, clm) in sorted(d.items(), key=lambda x: -x[1][0]):
    if pol <= 0:
        continue
    tot[0] += pol; tot[1] += clm
    if comp in ("GPIC", "PICC", "CPIC"):
        print(f"{comp:>6}  签单 {pol:>12,.0f}   结案 {clm:>10,.0f}   强度 {clm/pol*100:>6.2f}%")
print(f"合计    签单 {tot[0]:>12,.0f}   结案 {tot[1]:>10,.0f}   强度 {tot[1]/tot[0]*100:>6.2f}%")