# -*- coding: utf-8 -*-
"""理赔专项分析：从车险平台运行表提取出险率、赔付率、案均赔款、未决与时效指标。

数据源（均为 2026 年 1/1–10/31 年累计口径）：
  1) 平台运行-公司地市--交强险 / --商业险：45 家主体，按「全省 → 13 地市」分段堆叠；
  2) 平台运行-车辆种类--交强 / --商业：全省分车型，2025 vs 2026 同期；
  3) 分车型新车的分公司明细（结案件数 / 累计已决赔款），仅作补充视角。
"""
from __future__ import annotations

import argparse
import glob
import os
import re

import pandas as pd

ROOT = os.path.dirname(os.path.abspath(__file__))
DEFAULT_BASE = os.path.join(ROOT, "学习素材_202610")
ME = "国寿财险"

# 公司地市 sheet 列位（0-based）
# 注意：满期保费 / 未决赔款(满期) / 已决赔款(满期) / 满期赔付率 均为 2025|2026 双列！
#       2026 为偶数列右邻（交强 21/38/40/42，商业 24/42/44/46），
#       2025 为左列（交强 20/37/39/41，商业 23/41/43/45）。
#       2026-11-20 修正：原代码误取 2025 列，导致满期赔付率整体偏高约 5pp。
# 2026-11-20 二次修正：商业险 zero 原取 col33（"正常结案件数(五千元及以下)"），
#       实为小额正常结案件数；真正"零结案件数"在 col34。corp 交强 zero=col30 正确。
#       修正后我司商业零结占比 38.21%→29.65%、全省 32.67%→38.33%（方向由"高于"变"低于"）。
# 新增小额分层列（源表已有，供案件金额结构画像）：
#       交强 col29=正常结案件数(两千及以下)；
#       商业 col32=正常结案件数(万元及以下)、col33=正常结案件数(五千及以下)。
COL = {
    "交强险": dict(company=1, policies=7, premium=17, earned=21,
                 report=24, register=25, cancel=26, close=27, zero=30, paid=31,
                 pending_cnt=32, pending_amt=33, case_avg=34, freq=35,
                 simple=36, pending_earned=38, paid_earned=40,
                 mature=42, days_total=43, days_avg=44, small=29),
    "商业险": dict(company=1, policies=7, premium=20, earned=24,
                 report=27, register=28, cancel=29, close=30, zero=34, paid=35,
                 pending_cnt=36, pending_amt=37, case_avg=38, freq=39,
                 simple=40, pending_earned=42, paid_earned=44,
                 mature=46, days_total=47, days_avg=48,
                 small_wan=32, small_wu=33),
}
# 2025 同口径列（用于时间稳健性对照）
COL_PREV = {
    "交强险": dict(earned=20, pending_earned=37, paid_earned=39, mature=41),
    "商业险": dict(earned=23, pending_earned=41, paid_earned=43, mature=45),
}
NUM_KEYS = ("policies", "premium", "earned", "report", "register", "cancel",
            "close", "zero", "paid", "pending_cnt", "pending_amt", "case_avg",
            "freq", "simple", "pending_earned", "paid_earned", "mature",
            "days_total", "days_avg", "small", "small_wan", "small_wu")


def _s(v):
    if v is None or (isinstance(v, float) and v != v):
        return ""
    return str(v).strip()


def _n(v):
    try:
        f = float(v)
        return None if f != f else f
    except (TypeError, ValueError):
        return None


def _find(base, *patterns):
    for p in patterns:
        hits = sorted(glob.glob(os.path.join(base, "**", p), recursive=True))
        if hits:
            return hits[0]
    return None


def _rows_of_segment(d, c):
    """解析一个公司地市 sheet，返回 [(段名, 公司行索引列表, 合计行索引)]。"""
    segs, rows = [], []
    for i in range(4, len(d)):
        head = _s(d.iat[i, 0])
        comp = _s(d.iat[i, c["company"]])
        if "合计" in head:
            segs.append((head.replace("合计", "").strip(), rows, i))
            rows = []
        elif comp:
            rows.append(i)
    return segs


def _rec(d, i, c, cprev=None):
    r = {k: _n(d.iat[i, c[k]]) for k in NUM_KEYS if k in c}
    r["公司"] = _s(d.iat[i, c["company"]])
    r["行号"] = i
    if cprev:
        r["prev"] = {k: _n(d.iat[i, cprev[k]]) for k in cprev}
    return r


def _pct(v, d=2):
    return "—" if v is None else f"{v * 100:.{d}f}%"


def load(platform_path: str) -> dict:
    xl = pd.ExcelFile(platform_path)
    out = {"source": platform_path, "kinds": {}, "segments": {}, "cartype": {}}
    interval = {}
    if "统计区间" in xl.sheet_names:
        iv = pd.read_excel(platform_path, sheet_name="统计区间", header=None)
        for i in range(len(iv)):
            k = _s(iv.iat[i, 0])
            if k:
                interval[k] = " / ".join(x for x in (_s(iv.iat[i, j]) for j in (1, 2)) if x)
    out["interval"] = interval

    for kind, sheet in [("交强险", "公司地市--交强险"), ("商业险", "公司地市--商业险")]:
        if sheet not in xl.sheet_names:
            continue
        d = pd.read_excel(platform_path, sheet_name=sheet, header=None)
        c = COL[kind]
        segs = _rows_of_segment(d, c)
        out["segments"][kind] = segs
        if not segs:
            continue
        prov, rows, total_i = segs[0]
        cp = COL_PREV[kind]
        out["kinds"][kind] = {
            "province": prov,
            "companies": [_rec(d, i, c, cp) for i in rows],
            "market": _rec(d, total_i, c, cp),
            "segments": segs,
            "raw": d,
            "col": c,
            "col_prev": cp,
        }

    for kind, sheet in [("交强险", "车辆种类--交强"), ("商业险", "车辆种类--商业")]:
        if sheet not in xl.sheet_names:
            continue
        d = pd.read_excel(platform_path, sheet_name=sheet, header=None)
        rows = []
        for i in range(3, len(d)):
            vt, use = _s(d.iat[i, 0]), _s(d.iat[i, 1])
            if not vt or "合计" in vt:
                continue
            rows.append({
                "车辆种类": vt, "使用性质": use,
                "签单件数25": _n(d.iat[i, 2]), "签单件数26": _n(d.iat[i, 3]),
                "签单保费25": _n(d.iat[i, 4]), "签单保费26": _n(d.iat[i, 5]),
                "已决件数25": _n(d.iat[i, 6]), "已决件数26": _n(d.iat[i, 7]),
                "已决赔款25": _n(d.iat[i, 8]), "已决赔款26": _n(d.iat[i, 9]),
                "简单赔付率25": _n(d.iat[i, 14]), "简单赔付率26": _n(d.iat[i, 15]),
                "满期保费25": _n(d.iat[i, 16]), "满期保费26": _n(d.iat[i, 17]),
                "满期赔付率25": _n(d.iat[i, 22]), "满期赔付率26": _n(d.iat[i, 23]),
            })
        out["cartype"][kind] = rows
    xl.close()
    return out


def derived(r: dict) -> dict:
    """由源表字段派生比率（比率优先用源表直给值，避免口径偏差）。"""
    d = dict(r)
    g = lambda k: d.get(k)
    d["出险率"] = g("freq")
    d["简单赔付率"] = g("simple")
    d["满期赔付率"] = g("mature")
    d["结案率"] = g("close") / g("report") if g("report") and g("close") is not None else None
    d["零结占比"] = g("zero") / g("close") if g("close") and g("zero") is not None else None
    # 小额正常结案占比（源表已有分层件数；交强=两千及以下，商业=万元及以下/五千及以下）
    normal = None
    if g("small") is not None:      # 交强
        normal = g("close") - g("zero")
        d["小额占比"] = g("small") / normal if normal else None
    elif g("small_wan") is not None:  # 商业
        normal = g("close") - g("zero")
        d["小额占比"] = g("small_wan") / normal if normal else None
        d["小额占比5k"] = g("small_wu") / normal if normal else None
    d["案均未决"] = g("pending_amt") / g("pending_cnt") if g("pending_cnt") and g("pending_amt") is not None else None
    d["案均保费"] = g("premium") / g("policies") if g("policies") and g("premium") is not None else None
    return d


def summary(data: dict) -> str:
    lines = [f"数据源：{data['source']}"]
    lines.append("区间：" + str(data.get("interval")))
    for kind, b in data["kinds"].items():
        mk = derived(b["market"])
        me_rows = [r for r in b["companies"] if r["公司"] == ME]
        lines.append(f"\n=== {kind}｜{len(b['companies'])} 家主体；全省段={b['province']}；合计行={b['market']['行号']}")
        lines.append(f"全省：出险率 {_pct(mk['出险率'])} 简单赔付率 {_pct(mk['简单赔付率'])} "
                     f"满期赔付率 {_pct(mk['满期赔付率'])} 结案率 {_pct(mk['结案率'])} "
                     f"案均赔款 {mk['case_avg']:.0f} 支付周期 {mk['days_avg']:.2f}天")
        for r in me_rows:
            x = derived(r)
            lines.append(f"我司：出险率 {_pct(x['出险率'])} 简单赔付率 {_pct(x['简单赔付率'])} "
                         f"满期赔付率 {_pct(x['满期赔付率'])} 结案率 {_pct(x['结案率'])} "
                         f"案均赔款 {x['case_avg']:.0f} 支付周期 {x['days_avg']:.2f}天")
        lines.append("  公司名样例：" + "、".join(r["公司"] for r in b["companies"][:6]))
        lines.append("  分段：" + "、".join(f"{n}({len(rows)}家,合计{i})" for n, rows, i in b["segments"]))
    for kind, rows in data["cartype"].items():
        lines.append(f"\n=== 车型×{kind}：{len(rows)} 行；样例 {rows[0] if rows else '无'}")
    return "\n".join(lines)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--platform", default=_find(DEFAULT_BASE, "*平台运行情况*.xlsx"))
    a = ap.parse_args()
    print(summary(load(a.platform)))
