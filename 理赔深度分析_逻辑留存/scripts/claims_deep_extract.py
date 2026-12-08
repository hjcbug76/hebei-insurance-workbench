# -*- coding: utf-8 -*-
"""车险理赔深入分析 - 数据提取层（openpyxl，无 pandas）
输出：_claims_deep_data.json  供报告生成脚本消费。
口径全部沿用 claims_data.py 已验证列位（2026-11-20 修正版）。
"""
import glob, json, os, re
import openpyxl

# 路径可移植：默认沿用脚本所在目录，期号可用环境变量覆盖（默认 202610）
ROOT = os.path.dirname(os.path.abspath(__file__))
PERIOD = os.environ.get("CLAIMS_PERIOD", "202610")
BASE = os.path.join(ROOT, "数据", PERIOD)
PLAT = glob.glob(os.path.join(BASE, "*平台运行情况*.xlsx"))[0]
OUT = os.path.join(ROOT, "_claims_deep_data.json")

ME = "国寿财险"
# 关注对标主体（平台表用名）；平安保留但标注口径差异，重点人保/太保
FOCUS = {
    "me": "国寿财险", "picc": "人保财险", "cpic": "太保财险",
    "pa": "平安财险", "zhonghua": "中华联合", "taiping": "太平财险",
    "yangguang": "阳光财险", "tianan": "太平财险",
}
COMP_ORDER = ["国寿财险", "人保财险", "太保财险", "平安财险", "中华联合", "太平财险", "阳光财险"]

def s(v): return "" if v is None else str(v).strip()
def n(v):
    try:
        f = float(v); return None if f != f else f
    except (TypeError, ValueError):
        return None

# 列位（与 claims_data.py 一致）
COL = {
    "交强": dict(company=1, inquiry=2, confirm=4, conv_rate=6, policies=7,
              renew_pol=8, policies_yoy=9, renew_rate=10,
              report_renew=11, report_yoy=12, renew_after_claim=13,
              private_renew=14, private_pol_yoy=15, private_renew_rate=16,
              premium=17, premium_yoy=18, premium_growth=19, earned=21,
              new_pol=22, new_prem=23, report=24, register=25, cancel=26, close=27,
              normal_close=28, zero=30, paid=31,
              pending_cnt=32, pending_amt=33, case_avg=34, freq=35,
              simple=36, pending_earned=38, paid_earned=40, mature=42,
              days_total=43, days_avg=44, small=29,
              mature_prev=41, paid_earned_prev=39),
    "商业": dict(company=1, inquiry=2, confirm=4, conv_rate=6, policies=7,
              renew_pol=8, policies_yoy=9, renew_rate=10,
              report_renew=11, report_yoy=12, renew_after_claim=13,
              private_renew=17, private_pol_yoy=18, private_renew_rate=19,
              premium=20, premium_yoy=21, premium_growth=22, earned=24,
              new_pol=25, new_prem=26, report=27, register=28, cancel=29, close=30,
              normal_close=31, zero=34, paid=35,
              pending_cnt=36, pending_amt=37, case_avg=38, freq=39,
              simple=40, pending_earned_2025=41, pending_earned=42,
              paid_earned_2025=43, paid_earned=44, mature_2025=45, mature=46,
              days_total_wan=47, days_avg_wan=48,
              days_total_5k=49, days_avg_5k=50,
              small_wan=32, small_wu=33,
              mature_prev=45, paid_earned_prev=43),
}

def parse_segments(rows, c):
    """返回 [(段名, {公司:行号}, 合计行)]；首段为全省，无合计行标记时用行内'合计'识别"""
    segs, cur, total = [], {}, None
    for i in range(4, len(rows)):
        row = rows[i]
        head = s(row[0]) if len(row) > 0 else ""
        comp = s(row[c["company"]]) if len(row) > c["company"] else ""
        if "合计" in head:
            segs.append((head.replace("合计", "").strip(), cur, i))
            cur, total = {}, i
        elif comp:
            cur[comp] = i
    return segs

def rec(rows, i, c):
    r = {k: n(rows[i][c[k]]) for k in c if k != "company"}
    r["公司"] = s(rows[i][c["company"]])
    return r

def derived(r, kind):
    d = dict(r)
    g = lambda k: d.get(k)
    d["结案率"] = (g("close") / g("report")) if g("report") and g("close") is not None else None
    base = (g("close") - g("zero")) if g("close") is not None and g("zero") is not None else None
    if base and base > 0:
        if kind == "交强" and g("small") is not None:
            d["小额占比"] = g("small") / base
        if kind == "商业" and g("small_wan") is not None:
            d["小额占比"] = g("small_wan") / base
            d["小额占比5k"] = g("small_wu") / base
    d["案均未决"] = (g("pending_amt") / g("pending_cnt")) if g("pending_cnt") and g("pending_amt") is not None else None
    d["零结占比"] = (g("zero") / g("close")) if g("close") and g("zero") is not None else None
    d["注销率"] = (g("cancel") / g("report")) if g("report") and g("cancel") is not None else None
    d["立案率"] = (g("register") / g("report")) if g("report") and g("register") is not None else None
    d["未决率"] = (g("pending_cnt") / g("report")) if g("report") and g("pending_cnt") is not None else None
    # 满期赔付率同比变化（pp，存为分数差）
    if g("mature") is not None and g("mature_prev") is not None:
        d["mature_yoy_pp"] = g("mature") - g("mature_prev")
    # 已决/未决赔付率拆分（占满期保费）
    if g("earned") and g("paid_earned") is not None:
        d["已决赔付率"] = g("paid_earned") / g("earned")
    if g("earned") and g("pending_earned") is not None:
        d["未决赔付率"] = g("pending_earned") / g("earned")
    # 新车保费占比
    if g("premium") and g("new_prem") is not None:
        d["新车保费占比"] = g("new_prem") / g("premium")
    return d

def main():
    wb = openpyxl.load_workbook(PLAT, data_only=True, read_only=True)
    out = {"source": os.path.basename(PLAT), "kinds": {}, "cities": {}, "cartype": {}}
    # 统计区间
    iv = wb["统计区间"]
    interval = {}
    for row in iv.iter_rows(values_only=True):
        k = s(row[0]) if row else ""
        if k:
            interval[k] = " / ".join(x for x in (s(v) for v in row[1:3]) if x)
    out["interval"] = interval

    for kind, sheet in [("交强", "公司地市--交强险"), ("商业", "公司地市--商业险")]:
        rows = list(wb[sheet].iter_rows(values_only=True))
        c = COL[kind]
        segs = parse_segments(rows, c)
        # 全省段合计行：seg 首段的"合计"行即第49行；parse后首段total记录的是下一合计行索引
        # 直接用第一个"河北省合计"行
        prov_total_i = None
        for i in range(4, len(rows)):
            if "合计" in s(rows[i][0]) and "河北" in s(rows[i][0]):
                prov_total_i = i; break
        if prov_total_i is None:
            for i in range(4, len(rows)):
                if "合计" in s(rows[i][0]):
                    prov_total_i = i; break
        # 全省公司行：第1段（4..prov_total_i-1）
        prov_cm = {s(rows[i][c["company"]]): i for i in range(4, prov_total_i) if s(rows[i][c["company"]])}

        companies = {}
        for name in COMP_ORDER + ["合计"]:
            i = prov_total_i if name == "合计" else prov_cm.get(name)
            if i is None: continue
            companies[name] = derived(rec(rows, i, c), kind)
        out["kinds"][kind] = {
            "prov_total_row": prov_total_i,
            "companies": companies,
            "seg_names": [x[0] for x in segs],
        }

        # 地市级：只取关注公司 + 合计
        citydata = {}
        for segname, cm, tt in segs:
            if segname in ("河北省", "其他") or not segname:
                continue
            d = {}
            for name in ["合计"] + COMP_ORDER:
                i = tt if name == "合计" else cm.get(name)
                if i is None: continue
                d[name] = derived(rec(rows, i, c), kind)
            citydata[segname] = d
        out["cities"][kind] = citydata

    # 车辆种类 sheet：全省分车型（2025 vs 2026）
    for kind, sheet in [("交强", "车辆种类--交强"), ("商业", "车辆种类--商业")]:
        if sheet not in wb.sheetnames: continue
        rows = list(wb[sheet].iter_rows(values_only=True))
        items = []
        for i in range(3, len(rows)):
            row = rows[i]
            vt, use = s(row[0]), s(row[1])
            if not vt or "合计" in vt: continue
            items.append({
                "车辆种类": vt, "使用性质": use,
                "签单件数25": n(row[2]), "签单件数26": n(row[3]),
                "签单保费25": n(row[4]), "签单保费26": n(row[5]),
                "已决件数26": n(row[7]), "已决赔款26": n(row[9]),
                "简单赔付率25": n(row[14]), "简单赔付率26": n(row[15]),
                "满期保费26": n(row[17]),
                "满期赔付率25": n(row[22]), "满期赔付率26": n(row[23]),
            })
        out["cartype"][kind] = items
    wb.close()

    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)
    # 摘要
    print("区间:", interval)
    for kind in ["交强", "商业"]:
        print(f"\n===== {kind} 全省段（合计行{out['kinds'][kind]['prov_total_row']}）=====")
        ks = ["premium", "earned", "policies", "freq", "simple", "mature", "case_avg",
              "close", "结案率", "zero", "小额占比", "days_avg", "pending_amt", "pending_earned"]
        hdr = "主体".ljust(8) + "".join(k.rjust(11) for k in ks)
        print(hdr)
        for name in ["合计"] + COMP_ORDER:
            d = out["kinds"][kind]["companies"].get(name)
            if not d: continue
            line = name.ljust(8)
            for k in ks:
                v = d.get(k)
                line += ("—".rjust(11) if v is None else (f"{v:.4g}".rjust(11) if abs(v) >= 1 or v == 0 else f"{v*100:.2f}%".rjust(11)))
            print(line)
    print("\n地市:", list(out["cities"]["交强"].keys()))
    for kind in ["交强", "商业"]:
        print(f"车型{kind}: {len(out['cartype'].get(kind, []))} 行")
    print("\nJSON:", OUT)

if __name__ == "__main__":
    main()
