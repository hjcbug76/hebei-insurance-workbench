# -*- coding: utf-8 -*-
"""核查我司分车型表数据性质：行数、险种结构、件均，与同业对比。

结论：通过累计/当月比、逐行件均对比，判断 15.7% 缺口是覆盖缺失还是口径差异。
"""
from __future__ import annotations

import os
import pandas as pd
import config as C

BASE = os.path.dirname(os.path.abspath(__file__))
CT = os.path.join(BASE, "学习素材_202610", "分车型", "解包")
MAIN = os.path.join(BASE, "学习素材_202610",
                    "IAHB_01-2026年10月车险承保情况统计-20261103115022882.xlsx")


def _s(x):
    return str(x).strip() if x is not None and str(x) != "nan" else ""


def _n(x):
    try:
        return float(x)
    except Exception:
        return 0.0


def caliber_check():
    """判断我司分车型表是覆盖缺失还是口径差异。"""
    t = pd.read_excel(os.path.join(CT, "全量_投保.xlsx"), sheet_name="全量(分公司)", header=None)
    t = t.iloc[2:].copy()
    t["代码"] = t.iloc[:, 1].astype(str).str.strip()
    t["险种"] = t.iloc[:, 0].astype(str).str.strip()
    t["件"] = t.iloc[:, 4].apply(_n)
    t["保费"] = t.iloc[:, 6].apply(_n)
    t["基础"] = t.iloc[:, 8].apply(_n)
    t["本月件"] = t.iloc[:, 10].apply(_n)
    t["本月保费"] = t.iloc[:, 12].apply(_n)

    out = {}
    for code, label in [(C.ME_CODE, C.ME_SHORT), ("PICC", "人保财险")]:
        sub = t[t["代码"] == code]
        kinds = {}
        for k, kn in [("iaca", "商业险"), ("iaci", "交强险")]:
            s2 = sub[sub["险种"] == k]
            prem, pol = s2["保费"].sum(), s2["件"].sum()
            base = s2["基础"].sum()
            kinds[kn] = {
                "行数": len(s2), "件数": pol, "保费": prem,
                "件均": prem / pol if pol else 0,
                "基础件均": base / pol if pol else 0,
                "本月保费": s2["本月保费"].sum(), "本月件": s2["本月件"].sum(),
            }
        cum = sub["保费"].sum()
        mon = sub["本月保费"].sum()
        out[label] = {
            "险种": kinds, "累计保费": cum, "本月保费": mon,
            "年月比": cum / mon if mon else 0, "行数": len(sub),
        }
    return out


def main_premium():
    d = pd.read_excel(MAIN, sheet_name="签单口径", header=None)
    out = {}
    def norm(name):
        name = _s(name)
        if not name or name.startswith("zz"):
            return ""
        for full, short in C.COMPANY_SHORT.items():
            if full == name or name in full or full in name:
                return short
        return name
    for i in range(6, len(d)):
        if _s(d.iat[i, 0]) != "zz全省":
            continue
        c = norm(d.iat[i, 1])
        if c:
            out[c] = out.get(c, 0) + _n(d.iat[i, 8])
    return out


if __name__ == "__main__":
    c = caliber_check()
    mq = main_premium()
    for label, v in c.items():
        print(f"\n=== {label} 累计{v['累计保费']/1e8:.2f}亿 本月{v['本月保费']/1e8:.3f}亿 "
              f"年月比{v['年月比']:.1f} 行数{v['行数']} 主表年签{mq.get(label,0)/1e8:.2f}亿 ===")
        for kn, x in v["险种"].items():
            print(f"  {kn}: {x['行数']}行 件数{x['件数']:,.0f} 保费{x['保费']/1e8:.3f}亿 "
                  f"件均{x['件均']:.0f} 基础件均{x['基础件均']:.0f}")
