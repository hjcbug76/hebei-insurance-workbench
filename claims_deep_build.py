# -*- coding: utf-8 -*-
"""车险理赔深入分析 - 补充数据提取（C1 公司/地市、平台地市、分车型立方体）
追加到 _claims_deep_data.json。openpyxl 无 pandas。
"""
import glob, json, os
from collections import defaultdict
import openpyxl

# 路径可移植：默认沿用脚本所在目录，期号可用环境变量覆盖（默认 202610）
ROOT = os.path.dirname(os.path.abspath(__file__))
PERIOD = os.environ.get("CLAIMS_PERIOD", "202610")
BASE = os.path.join(ROOT, "数据", PERIOD)
JSON = os.path.join(ROOT, "_claims_deep_data.json")
C1 = glob.glob(os.path.join(BASE, "C1*.xlsx"))[0]
PLAT = glob.glob(os.path.join(BASE, "*平台运行情况*.xlsx"))[0]
FEN = os.path.join(BASE, "分车型", "解包")

def s(v): return "" if v is None else str(v).strip()
def n(v):
    try:
        f = float(v); return None if f != f else f
    except (TypeError, ValueError):
        return None

# C1 公司全称 -> 简称
C1MAP = {
    "中国人民财产": "人保财险", "中国太平洋财产": "太保财险", "中国平安财产": "平安财险",
    "中国人寿财产": "国寿财险", "中华联合": "中华联合", "中国太平": "太平财险",
    "阳光财产": "阳光财险",
}
def short(name):
    for k, v in C1MAP.items():
        if k in name:
            return v
    return name[:10]

def load_json():
    with open(JSON, encoding="utf-8") as f:
        return json.load(f)

def save_json(d):
    with open(JSON, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)

# ============ 1. C1 公司级 + 地市级简单赔付率 ============
def extract_c1():
    # 公司表/地市表数据行超出 read_only 的 max_row 元数据，需普通模式加载
    w = openpyxl.load_workbook(C1, data_only=True, read_only=False)
    out = {"company": {}, "city": {}}
    # 列位: 车险合计 累计10 赔案件数14 赔款金额15 简单赔付率16
    #       交强 累计18 保单件数22 赔案件数23 赔款金额24 简单赔付率25
    #       商业 累计27 保单件数31 赔案件数32 赔款金额33 简单赔付率34
    C = {
        "车险": dict(prem=10, claims=14, paid=15, sr=16),
        "交强": dict(prem=18, policies=22, claims=23, paid=24, sr=25),
        "商业": dict(prem=27, policies=31, claims=32, paid=33, sr=34),
    }
    def rowrec(row):
        r = {}
        for k, m in C.items():
            r[k] = {kk: n(row[i]) for kk, i in m.items()}
        return r

    ws = w["财产险分险种业务统计月度报表-公司"]
    for row in ws.iter_rows(values_only=True):
        nm = s(row[0])
        if not nm or "公司" in nm[:6] or "河北省财产险" in nm or "序号" in nm: continue
        if n(row[10]) is None: continue  # 累计保费为空则跳过表头行
        sh = short(nm)
        out["company"][sh] = rowrec(row)
    # 地市表
    ws = w["财产险分险种业务统计月度报表-地市"]
    for row in ws.iter_rows(values_only=True):
        nm = s(row[0])
        if not nm or "地区" in nm[:4] or "河北省财产险" in nm: continue
        if n(row[10]) is None: continue
        out["city"][nm] = rowrec(row)
    w.close()
    return out

# ============ 2. 平台地市级对标（交强+商业，满期赔付率/出险率/案均） ============
PLAT_COL = {
    "交强": dict(company=1, premium=17, case_avg=34, freq=35, simple=36, mature=42, days_avg=44),
    "商业": dict(company=1, premium=20, case_avg=38, freq=39, simple=40, mature=46, days_avg=48),
}
def extract_city_bench():
    w = openpyxl.load_workbook(PLAT, data_only=True, read_only=True)
    out = {}
    focus = ["国寿财险", "人保财险", "太保财险", "平安财险", "合计"]
    for kind, sheet in [("交强", "公司地市--交强险"), ("商业", "公司地市--商业险")]:
        rows = list(w[sheet].iter_rows(values_only=True))
        c = PLAT_COL[kind]
        segs, cur = [], {}
        for i in range(4, len(rows)):
            head = s(rows[i][0]); comp = s(rows[i][c["company"]])
            if "合计" in head:
                segs.append((head.replace("合计", "").strip(), cur, i)); cur = {}
            elif comp:
                cur[comp] = i
        d = {}
        for nm, cm, tt in segs:
            if nm in ("河北省", "其他") or not nm: continue
            rec = {}
            for f in focus:
                i = tt if f == "合计" else cm.get(f)
                if i is None: continue
                rec[f] = {k: n(rows[i][c[k]]) for k in c if k != "company"}
            d[nm] = rec
        out[kind] = d
    w.close()
    return out

# ============ 3. 分车型立方体：按公司×车辆种类聚合案均赔款 ============
CODEMAP = {"GPIC": "国寿财险", "PICC": "人保财险", "CPIC": "太保财险", "PAIC": "平安财险"}
FOCUS_CODE = set(CODEMAP)
def extract_by_cartype():
    """返回 {kind: {company: {cartype: {prem, policies, closed, paid, case_avg, close_intensity}}}}"""
    out = {}
    for fn, kind in [("全量_投保分地市商业.xlsx", "商业"), ("全量_投保分地市交强.xlsx", "交强")]:
        fp = os.path.join(FEN, fn)
        if not os.path.exists(fp): continue
        w = openpyxl.load_workbook(fp, data_only=True, read_only=True)
        ws = w[w.sheetnames[1]]
        it = ws.iter_rows(values_only=True)
        next(it); next(it)  # 投保口径 + 表头
        agg = defaultdict(lambda: dict(prem=0.0, policies=0.0, closed=0.0, paid=0.0))
        for row in it:
            code = s(row[3])
            if code not in FOCUS_CODE: continue
            cartype = s(row[5]).strip()
            if not cartype or cartype == "None": continue
            prem = n(row[9]) or 0; pol = n(row[7]) or 0
            closed = n(row[19]) or 0; paid = n(row[20]) or 0
            key = (code, cartype)
            a = agg[key]
            a["prem"] += prem; a["policies"] += pol
            a["closed"] += closed; a["paid"] += paid
        comp = defaultdict(dict)
        for (code, ct), a in agg.items():
            if a["policies"] <= 0 or a["closed"] <= 0: continue
            comp[CODEMAP[code]][ct] = {
                "prem": round(a["prem"], 1),
                "policies": int(a["policies"]),
                "closed": int(a["closed"]),
                "paid": round(a["paid"], 1),
                "case_avg": round(a["paid"] / a["closed"], 1),
                "close_intensity": round(a["closed"] / a["policies"] * 100, 2),  # 结案÷保单 %
            }
        out[kind] = {k: dict(v) for k, v in comp.items()}
        w.close()
    return out

def main():
    d = load_json()
    print("提取 C1...")
    d["c1"] = extract_c1()
    print("提取平台地市对标...")
    d["bench_city"] = extract_city_bench()
    print("提取分车型立方体(按公司×车型)...")
    d["cartype_byco"] = extract_by_cartype()
    save_json(d)

    # 摘要
    print("\n===== C1 公司级简单赔付率(%) =====")
    print("主体".ljust(10) + "车险".rjust(8) + "交强".rjust(8) + "商业".rjust(8))
    for name in ["国寿财险", "人保财险", "太保财险", "平安财险", "中华联合"]:
        r = d["c1"]["company"].get(name)
        if not r: continue
        print(name.ljust(10) + f"{r['车险']['sr'] or 0:8.2f}" + f"{r['交强']['sr'] or 0:8.2f}" + f"{r['商业']['sr'] or 0:8.2f}")
    print("\n===== 分车型案均赔款(商业, 元) —— 我司 vs 人保 vs 太保 =====")
    ct = d["cartype_byco"].get("商业", {})
    # 取三家都有的车型，按我司案均排序
    allct = set()
    for co in ["国寿财险", "人保财险", "太保财险"]:
        allct |= set(ct.get(co, {}).keys())
    rows = []
    for c in allct:
        me = ct.get("国寿财险", {}).get(c); picc = ct.get("人保财险", {}).get(c); cpic = ct.get("太保财险", {}).get(c)
        if not me or me["closed"] < 100: continue
        rows.append((c, me["case_avg"], me["closed"], (picc or {}).get("case_avg"), (cpic or {}).get("case_avg"), me["close_intensity"]))
    rows.sort(key=lambda x: -x[1])
    print("车型".ljust(24) + "我司案均".rjust(10) + "件数".rjust(8) + "人保".rjust(9) + "太保".rjust(9) + "我司结案强度".rjust(12))
    for r in rows[:20]:
        print(r[0][:22].ljust(24) + f"{r[1]:10.0f}" + f"{r[2]:8d}" + (f"{r[3]:9.0f}" if r[3] else "—".rjust(9)) + (f"{r[4]:9.0f}" if r[4] else "—".rjust(9)) + f"{r[5]:12.2f}%")
    print("\nJSON updated:", JSON)

if __name__ == "__main__":
    main()
