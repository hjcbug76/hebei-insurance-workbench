# -*- coding: utf-8 -*-
"""探查2：公司名清单 + 全省合计行 + 分车型数据sheet表头与字段"""
import glob, os
import openpyxl

BASE = r"D:\河北财险行业分析工作台\数据\202610"
PLAT = glob.glob(os.path.join(BASE, "*平台运行情况*.xlsx"))[0]
def s(v): return "" if v is None else str(v).strip()

wb = openpyxl.load_workbook(PLAT, data_only=True, read_only=True)
for kind, sheet, ccol in [("交强", "公司地市--交强险", 1), ("商业", "公司地市--商业险", 1)]:
    print(f"\n===== {sheet} 前56行 [行号|col0|col1] =====")
    rows = list(wb[sheet].iter_rows(values_only=True, max_row=56))
    for i, row in enumerate(rows):
        print(f"  {i:>3} | {s(row[0])[:14]:<14} | {s(row[ccol])[:18]}")
wb.close()

print("\n\n===== 分车型 全量_投保分地市商业.xlsx 全部sheet =====")
fp = os.path.join(BASE, "分车型", "解包", "全量_投保分地市商业.xlsx")
w = openpyxl.load_workbook(fp, data_only=True, read_only=True)
print("SHEETS:", w.sheetnames)
for sh in w.sheetnames[1:]:
    ws = w[sh]
    it = ws.iter_rows(values_only=True)
    hdr = next(it, None)
    cols = [s(x) for x in hdr] if hdr else []
    print(f"\n--sheet[{sh}] 列数={len(cols)}--")
    print("  列头:", " | ".join(f"{j}:{x}" for j, x in enumerate(cols)))
    for k in range(2):
        r = next(it, None)
        if r:
            print(f"  行{k}:", " | ".join(f"{j}:{s(x)[:16]}" for j, x in enumerate(r)))
w.close()
