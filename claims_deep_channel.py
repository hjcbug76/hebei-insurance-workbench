"""车险理赔深入分析 - 补充提取：渠道立方体 / 三因子逐次替代 / 案件漏斗 / 改善空间
吸收千问报告方法，修正其归因占比与案均口径错误。
"""
import json, os, glob
from collections import defaultdict
import openpyxl

# 路径可移植：默认沿用脚本所在目录，期号可用环境变量覆盖（默认 202610）
BASE = os.path.dirname(os.path.abspath(__file__))
PERIOD = os.environ.get("CLAIMS_PERIOD", "202610")
FEN = os.path.join(BASE, "数据", PERIOD, "分车型", "解包")
DATA = os.path.join(BASE, "_claims_deep_data.json")
CODEMAP = {"GPIC": "国寿财险", "PICC": "人保财险", "CPIC": "太保财险", "PAIC": "平安财险"}
FOCUS = set(CODEMAP)

def s(v): return "" if v is None else str(v).strip()
def n(v):
    if v is None or v == "" or v == "-" or v == "None": return 0.0
    try: return float(v)
    except: return 0.0

def load(): return json.load(open(DATA, encoding="utf-8"))
def save(d): json.dump(d, open(DATA, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# ---------- 1. 渠道立方体 ----------
def extract_channel():
    out = {}
    for fn, kind in [("全量_投保分地市商业.xlsx", "商业"), ("全量_投保分地市交强.xlsx", "交强")]:
        fp = os.path.join(FEN, fn)
        if not os.path.exists(fp): continue
        w = openpyxl.load_workbook(fp, data_only=True, read_only=True)
        ws = w[w.sheetnames[1]]
        it = ws.iter_rows(values_only=True)
        next(it); next(it)
        agg = defaultdict(lambda: dict(pol=0.0, prem=0.0, base=0.0, closed=0.0, paid=0.0))
        for row in it:
            code = s(row[3])[:4]
            if code not in FOCUS: continue
            ch = s(row[6]).strip()
            if not ch or ch == "None" or ch == "空": continue
            a = agg[(code, ch)]
            a["pol"]  += n(row[7])
            a["prem"] += n(row[9])
            a["base"] += n(row[11])
            a["closed"] += n(row[19])
            a["paid"] += n(row[20])
        comp = defaultdict(dict)
        for (code, ch), a in agg.items():
            if a["pol"] <= 0 or a["closed"] <= 0: continue
            comp[CODEMAP[code]][ch] = dict(
                prem=round(a["prem"] / 1e4, 1),           # 万元
                closed=int(a["closed"]),
                paid=round(a["paid"] / 1e4, 1),           # 万元
                lr=round(a["paid"] / a["prem"] * 100, 2) if a["prem"] else None,
                case_avg=round(a["paid"] / a["closed"], 0),
                freq=round(a["closed"] / a["pol"] * 100, 2),
                disc=round(a["prem"] / a["base"] * 100, 2) if a["base"] else None,  # 签单/基础
                pp=round(a["prem"] / a["pol"], 0),
            )
        out[kind] = {k: dict(v) for k, v in comp.items()}
        w.close()
    return out

# ---------- 2. 三因子逐次替代（修正千问错误） ----------
def factor_decomp(K):
    """顺序：件均保费 -> 结案强度 -> 案均(含零结)。每步只替换一个因子。"""
    res = {}
    for kind in ["交强", "商业"]:
        kk = K[kind]["companies"]
        for target in ["人保财险", "太保财险"]:
            if kind == "交强" and target != "人保财险":  # 只给人保做交强示范
                continue
            me, tg = kk.get("国寿财险"), kk.get(target)
            if not me or not tg: continue
            ppm, ppt = me["premium"]/me["policies"], tg["premium"]/tg["policies"]
            cm, ct = me["close"]/me["policies"], tg["close"]/tg["policies"]
            am, at = me["paid"]/me["close"], tg["paid"]/tg["close"]
            steps = [
                ("我司基准", ppm, cm, am),
                ("换件均保费", ppt, cm, am),
                ("再换结案强度", ppt, ct, am),
                ("再换案均", ppt, ct, at),
            ]
            vals = []
            base = None
            for nm, p, c, a in steps:
                sr = c * a / p
                vals.append(dict(step=nm, pp=round(p,2), close=round(c*100,4), avg=round(a,1), sr=round(sr*100,4)))
            for i in range(1, len(vals)):
                vals[i]["delta"] = round(vals[i-1]["sr"] - vals[i]["sr"], 4)
            total = vals[0]["sr"] - vals[-1]["sr"]
            for v in vals[1:]:
                v["share"] = round(v.get("delta", 0) / total * 100, 1) if total else 0
            res[f"{kind}_vs_{target}"] = dict(steps=vals, total=round(total, 4), gap=round(vals[0]["sr"]-kk[target]["simple"]*100, 4))
    return res

# ---------- 3. 案件流转漏斗 ----------
def funnel(K):
    out = {}
    for kind in ["交强", "商业"]:
        kk = K[kind]["companies"]
        out[kind] = {}
        for co in ["国寿财险", "人保财险", "太保财险", "平安财险", "合计"]:
            v = kk.get(co)
            if not v: continue
            rp, reg, cl = v.get("report"), v.get("register"), v.get("close")
            zero, cancel = v.get("zero"), v.get("cancel")
            paid_cnt = (cl - zero) if cl and zero is not None else None
            out[kind][co] = dict(
                report=rp, register=reg, close=cl, zero=zero, cancel=cancel,
                reg_rate=round(reg/rp*100,2) if rp and reg else None,
                cancel_rate=round(cancel/reg*100,2) if reg and cancel else None,
                zero_rate=round(zero/cl*100,2) if cl and zero else None,
                paid_cnt=paid_cnt,
                paid_from_report=round(paid_cnt/rp*100,2) if rp and paid_cnt else None,
            )
    return out

# ---------- 4. 改善空间金额化（按修正后归因） ----------
def uplift(K, fd):
    """总空间 = 我司简单赔付率 - 人保简单赔付率 × 我司签单保费
       按逐次替代占比拆分（修正千问错误）"""
    kk = K["商业"]["companies"]
    me, tg = kk["国寿财险"], kk["人保财险"]
    gap_pp = (me["simple"] - tg["simple"]) * 100
    premium_wan = me["premium"] / 1e4  # 源表保费为元 → 转万元
    total = premium_wan * gap_pp / 100  # 万元
    decomp = fd.get("商业_vs_人保财险", {}).get("steps", [])
    shares = {}
    if len(decomp) >= 4:
        shares = {"定价(件均保费)": decomp[1]["share"],
                  "频次(结案强度)": decomp[2]["share"],
                  "案均(单案金额)": decomp[3]["share"]}
    return dict(gap_pp=round(gap_pp,2), premium=round(premium_wan,1),
                total=round(total,0), by_factor={k: round(total*v/100,0) for k,v in shares.items()},
                shares=shares)

def main():
    d = load()
    print("提取渠道立方体...")
    d["channel"] = extract_channel()
    print("计算三因子逐次替代...")
    d["factor"] = factor_decomp(d["kinds"])
    print("计算案件漏斗...")
    d["funnel"] = funnel(d["kinds"])
    print("计算改善空间...")
    d["uplift"] = uplift(d["kinds"], d["factor"])
    save(d)
    # 打印校验
    print("\n=== 渠道(商业) 我司 vs 人保 vs 太保 ===")
    ch = d["channel"]["商业"]
    for c in ["专业代理业务", "个人代理业务", "兼业代理业务", "传统直销业务", "经纪业务", "电子商务业务"]:
        parts = [f"{x[:4]}={ch.get(x,{}).get(c,{}).get('lr','—')}%" for x in ["国寿财险","人保财险","太保财险"]]
        print(c.ljust(10), " ".join(parts))
    print("\n=== 三因子逐次替代(商业 vs 人保) ===")
    for st in d["factor"]["商业_vs_人保财险"]["steps"]:
        print(f"  {st['step']:<10} SR={st['sr']:>7.2f}%  本步收窄={st.get('delta','—')}  占比={st.get('share','—')}%")
    print("\n=== 案件漏斗(商业) ===")
    for co, v in d["funnel"]["商业"].items():
        print(f"  {co:<6} 报案→立案={v['reg_rate']}% 零结率={v['zero_rate']}% 报案→实赔={v['paid_from_report']}%")

if __name__ == "__main__":
    main()
