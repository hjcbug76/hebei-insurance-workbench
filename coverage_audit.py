# -*- coding: utf-8 -*-
"""分车型明细表覆盖缺口审计。

回答三个问题：
1. 各公司「分车型保费 / 主表保费」比值是否普遍约 16%？（否，中位数约 100%）
2. 我司缺失哪些车型 / 使用性质 / 区县？缺口能否靠「放大」还原？
3. 缺口能否支撑「风险筛选 vs 价格不足」的严格拆分？

所有结论基于源文件实测，不做超出数据的推断。
"""
from __future__ import annotations

import os
import statistics as st

import pandas as pd

import config as C

BASE = os.path.dirname(os.path.abspath(__file__))
MAIN = os.path.join(BASE, "学习素材_202610",
                    "IAHB_01-2026年10月车险承保情况统计-20261103115022882.xlsx")
CT = os.path.join(BASE, "学习素材_202610", "分车型", "解包")
PLATFORM = os.path.join(BASE, "学习素材_202610",
                        "IAHB_01-2026年10月份车险平台运行情况-20261105145134868.xlsx")

PEERS = ["国寿财险", "人保财险", "太保财险", "平安产险", "阳光产险", "中华财险"]


def _s(x):
    return str(x).strip() if x is not None and str(x) != "nan" else ""


def _n(x):
    try:
        return float(x)
    except Exception:
        return 0.0


def _norm(name):
    name = _s(name)
    if not name or name.startswith("zz"):
        return ""
    for full, short in C.COMPANY_SHORT.items():
        if full == name or name in full or full in name:
            return short
    return name


def main_premium():
    """主表公司级年累计签单保费（签单口径 c8）。"""
    d = pd.read_excel(MAIN, sheet_name="签单口径", header=None)
    out = {}
    for i in range(6, len(d)):
        if _s(d.iat[i, 0]) != "zz全省":
            continue
        comp = _norm(d.iat[i, 1])
        if comp:
            out[comp] = out.get(comp, 0) + _n(d.iat[i, 8])
    return out


def cartype_premium(fname="全量_投保.xlsx"):
    d = pd.read_excel(os.path.join(CT, fname), sheet_name="全量(分公司)", header=None)
    out = {}
    for i in range(2, len(d)):
        code = _s(d.iat[i, 1])
        if not code:
            continue
        comp = C.CODE_MAP.get(code, code)
        out[comp] = out.get(comp, 0) + _n(d.iat[i, 6])
    return out


def vehicle_catalog():
    """全行业车型目录、我司出现车型、缺失车型及其行业保费。"""
    d = pd.read_excel(os.path.join(CT, "全量_投保.xlsx"), sheet_name="全量(分公司)", header=None)
    d = d.iloc[2:].copy()
    d.columns = ["险种", "代码", "性质", "车型", "件数", "件数同期", "保费", "保费同期"] + [f"x{i}" for i in range(8, 16)]
    d["代码"] = d["代码"].astype(str).str.strip()
    d["保费"] = d["保费"].apply(_n)
    d["件数"] = d["件数"].apply(_n)
    me = d[d["代码"] == C.ME_CODE]
    allv = d.groupby("车型")["保费"].sum()
    mev = set(me["车型"])
    miss = allv[~allv.index.isin(mev)].sort_values(ascending=False)
    total = allv.sum()
    covered = {v: (me[me["车型"] == v]["保费"].sum() / allv[v]) for v in mev if allv[v]}
    return {
        "全行业总保费": total,
        "行业车型数": len(allv),
        "我司出现车型数": len(mev),
        "缺失车型": [(v, p, p / total) for v, p in miss.items() if _s(v) not in ("车辆种类", "")],
        "缺失保费占比": miss.sum() / total,
        "主力车型覆盖": {v: covered.get(v) for v in ["六座以下客车", "二吨以下货车", "六座至十座客车"]},
        "我司性质": {u: g["保费"].sum() / me["保费"].sum() for u, g in me.groupby("性质")},
    }


def city_coverage():
    """分地市表：我司区县覆盖（论证缺口是选择性样本而非比例抽样）。"""
    f = os.path.join(CT, "全量_投保分地市交强.xlsx")
    d = pd.read_excel(f, sheet_name="分地市全量(分公司)", header=None)
    d.columns = ["险种", "地市", "区县", "公司", "性质", "车型", "渠道", "件数", "件数同期",
                 "保费", "保费同期", "基础保费", "基础同期", "当月件", "当月件同期",
                 "当月保费", "当月保费同期", "当月基础", "当月基础同期", "结案件", "已决赔款"]
    d["公司"] = d["公司"].astype(str).str.strip()
    d["保费"] = d["保费"].apply(_n)
    out = {}
    for city, g in d[d["地市"] != "地市名称"].groupby("地市"):
        mine = g[g["公司"] == C.ME_CODE]
        out[city] = {
            "我司区县数": mine["区县"].nunique(),
            "全省区县数": g["区县"].nunique(),
            "我司保费": mine["保费"].sum(),
            "全省保费": g["保费"].sum(),
        }
    return out


def audit():
    mq = main_premium()
    ct = cartype_premium()
    # 多代码映射到同一简称 → 分车型保费被重复累加，比值会虚高，需标注
    from collections import Counter
    code_count = Counter(C.CODE_MAP.values())
    multi_code = {k for k, v in code_count.items() if v > 1}
    ratios = []
    for comp in sorted(set(mq) | set(ct)):
        if mq.get(comp, 0) <= 1e8:      # 主表保费 > 1 亿才纳入，剔除极小主体
            continue
        ratios.append({"公司": comp, "分车型": ct.get(comp, 0), "主表": mq[comp],
                       "比值": ct.get(comp, 0) / mq[comp],
                       "备注": "多代码合并，比值虚高" if comp in multi_code else ""})
    valid = [r["比值"] for r in ratios if r["比值"] > 0]
    ours = next((r for r in ratios if r["公司"] == "国寿财险"), None)
    return {
        "ratios": sorted(ratios, key=lambda r: -r["比值"]),
        "median": st.median(valid) if valid else None,
        "ours": ours,
        "peers": [r for r in ratios if r["公司"] in PEERS],
        "vehicles": vehicle_catalog(),
        "cities": city_coverage(),
    }


if __name__ == "__main__":
    a = audit()
    print(f"主表>1亿主体 {len(a['ratios'])} 家 | 比值中位数 {a['median']*100:.1f}%")
    for r in a["peers"]:
        print(f"  {r['公司']:<8} {r['比值']*100:6.1f}%  ({r['分车型']/1e8:.2f}/{r['主表']/1e8:.2f}亿)")
    v = a["vehicles"]
    print(f"\n行业车型 {v['行业车型数']} 类，我司 {v['我司出现车型数']} 类，缺失 {len(v['缺失车型'])} 类")
    print(f"缺失车型行业保费占比 {v['缺失保费占比']*100:.2f}%")
    print("主力车型我司/行业覆盖:", {k: f"{x*100:.1f}%" for k, x in v["主力车型覆盖"].items()})
    print("\n区县覆盖:")
    for c, d in a["cities"].items():
        print(f"  {c:<8} 我司{d['我司区县数']}/{d['全省区县数']} 区县")
