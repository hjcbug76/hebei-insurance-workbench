# -*- coding: utf-8 -*-
"""指标计算：份额 / 同比 / 赔付率 / 排名 / 强弱诊断 / 摘要结论。

所有计算均以 ALL 行为分母，明细行只做累加，避免重复计数。
"""
from __future__ import annotations

from typing import Iterable

import pandas as pd

from .loader import ALL_COMPANY, MarketData, is_all


def _pct(num, den):
    if den is None or pd.isna(den) or float(den) == 0 or num is None or pd.isna(num):
        return None
    return float(num) / float(den) * 100.0


def _safe(v):
    if v is None or pd.isna(v):
        return None
    return float(v)


def _all_row(d: pd.DataFrame) -> pd.DataFrame:
    # 空 DataFrame 上 .apply() 会得到 object dtype，取反/索引会被 pandas 当成列选择，
    # 导致后续列名丢失（KeyError）。显式 astype(bool) 保证始终是行掩码。
    if d.empty:
        return d
    return d[d["company_code"].apply(is_all).astype(bool)]


def _me_row(d: pd.DataFrame, me_code: str) -> pd.DataFrame:
    if d.empty:
        return d
    return d[(d["company_code"].astype(str).str.strip() == str(me_code).strip()).astype(bool)]


def _detail(d: pd.DataFrame) -> pd.DataFrame:
    if d.empty:
        return d
    return d[(~d["company_code"].apply(is_all).astype(bool)).astype(bool)]


def _rank(d: pd.DataFrame, me_code: str):
    ranked = (_detail(d).dropna(subset=["premium_cumulative"])
              .sort_values("premium_cumulative", ascending=False))
    codes = ranked["company_code"].astype(str).tolist()
    return (codes.index(str(me_code)) + 1 if str(me_code) in codes else None), ranked


def province_summary(md: MarketData, me_code: str,
                     peers: Iterable[str],
                     peer_names: dict | None = None) -> pd.DataFrame:
    """省级：各险种大类 × (行业总量 / 我司 / 份额 / 同比 / 赔付率 / 对手份额)。"""
    prov = md.province()
    peer_names = peer_names or {}
    rows = []
    for cat in md.categories or list(dict.fromkeys(prov["category"].dropna().tolist())):
        d = prov[prov["category"] == cat]
        a, m = _all_row(d), _me_row(d, me_code)

        def first(frame, col):
            return _safe(frame[col].iloc[0]) if len(frame) else None

        total_prem = first(a, "premium_cumulative")
        me_prem = first(m, "premium_cumulative")
        rank, _ = _rank(d, me_code)

        rec = {
            "险种类别": cat,
            "行业累计保费(万)": total_prem,
            "行业当月保费(万)": first(a, "premium_current"),
            "行业同比%": first(a, "yoy_pct"),
            "行业赔款(万)": first(a, "claim_amount"),
            "行业赔付率%": first(a, "loss_ratio_pct"),
            "我司累计保费(万)": me_prem,
            "我司当月保费(万)": first(m, "premium_current"),
            "我司份额%": _pct(me_prem, total_prem),
            "我司同比%": first(m, "yoy_pct"),
            "我司赔款(万)": first(m, "claim_amount"),
            "我司赔付率%": first(m, "loss_ratio_pct"),
            "我司排名": rank,
            "参与主体数": int(len(_detail(d).dropna(subset=["premium_cumulative"]))),
        }
        for pc in peers:
            pr = d[d["company_code"].astype(str).str.strip() == str(pc).strip()]
            label = peer_names.get(pc) or str(pc)
            rec[f"份额_{label}"] = _pct(first(pr, "premium_cumulative"), total_prem)
        rows.append(rec)
    return pd.DataFrame(rows)


def city_summary(md: MarketData, category: str, me_code: str,
                 peer_names: dict | None = None) -> pd.DataFrame:
    """地市级：指定险种大类的各地市 × 我司表现。"""
    d = md.city()
    d = d[d["category"] == category]
    rows = []
    for region in dict.fromkeys(x for x in d["region"].dropna().tolist() if str(x).strip()):
        g = d[d["region"] == region]
        a, m = _all_row(g), _me_row(g, me_code)
        total_prem = _safe(a["premium_cumulative"].iloc[0]) if len(a) else None
        me_prem = _safe(m["premium_cumulative"].iloc[0]) if len(m) else None
        rank, ranked = _rank(g, me_code)
        rows.append({
            "地市": region,
            "地市合计保费(万)": total_prem,
            "地市合计同比%": _safe(a["yoy_pct"].iloc[0]) if len(a) else None,
            "地市赔付率%": _safe(a["loss_ratio_pct"].iloc[0]) if len(a) else None,
            "我司保费(万)": me_prem,
            "我司份额%": _pct(me_prem, total_prem),
            "我司同比%": _safe(m["yoy_pct"].iloc[0]) if len(m) else None,
            "我司赔款(万)": _safe(m["claim_amount"].iloc[0]) if len(m) else None,
            "我司赔付率%": _safe(m["loss_ratio_pct"].iloc[0]) if len(m) else None,
            "我司排名": rank,
            "参与主体数": int(len(ranked)),
        })
    out = pd.DataFrame(rows)
    if len(out):
        out = out.sort_values("地市合计保费(万)", ascending=False, na_position="last").reset_index(drop=True)
    return out


def city_competitors(md: MarketData, category: str, me_code: str,
                     top_n: int = 8) -> pd.DataFrame:
    """每个地市：保费 TOP N 主体 + 我司（若不在 TOP N 则追加一行）。"""
    d = md.city()
    d = d[d["category"] == category]
    frames = []
    for region in dict.fromkeys(x for x in d["region"].dropna().tolist() if str(x).strip()):
        g = d[d["region"] == region]
        a = _all_row(g)
        total_prem = _safe(a["premium_cumulative"].iloc[0]) if len(a) else None
        ranked = (_detail(g).dropna(subset=["premium_cumulative"])
                  .sort_values("premium_cumulative", ascending=False))
        top = ranked.head(max(1, int(top_n)))
        me = ranked[ranked["company_code"].astype(str).str.strip() == str(me_code).strip()]
        if len(me) and str(me_code).strip() not in top["company_code"].astype(str).tolist():
            top = pd.concat([top, me], ignore_index=True)

        for _, r in top.iterrows():
            prem = _safe(r["premium_cumulative"])
            frames.append({
                "地市": region,
                "险种类别": category,
                "公司编码": r["company_code"],
                "公司名称": r["company_name"],
                "累计保费(万)": prem,
                "份额%": _pct(prem, total_prem),
                "累计同比%": _safe(r["yoy_pct"]),
                "赔付率%": _safe(r["loss_ratio_pct"]),
                "是否我司": "★" if str(r["company_code"]).strip() == str(me_code).strip() else "",
            })
    out = pd.DataFrame(frames)
    if len(out):
        out = out.sort_values(["地市", "累计保费(万)"],
                              ascending=[True, False]).reset_index(drop=True)
    return out


def city_matrix(md: MarketData, me_code: str) -> pd.DataFrame:
    """地市 × 险种 的我司份额矩阵（透视），便于一眼看强弱。"""
    city = md.city()
    rows = []
    for region in md.cities:
        g = city[city["region"] == region]
        rec = {"地市": region}
        for cat in md.categories:
            gg = g[g["category"] == cat]
            a, m = _all_row(gg), _me_row(gg, me_code)
            tp = _safe(a["premium_cumulative"].iloc[0]) if len(a) else None
            mp = _safe(m["premium_cumulative"].iloc[0]) if len(m) else None
            rec[f"{cat}_份额%"] = _pct(mp, tp)
            rec[f"{cat}_保费(万)"] = mp
        rows.append(rec)
    return pd.DataFrame(rows)


def diagnose(md: MarketData, me_code: str) -> pd.DataFrame:
    """强弱项诊断：对比各地市与全省均值的份额差，标注机会/风险。"""
    city, prov = md.city(), md.province()
    rows = []
    for cat in md.categories:
        d = city[city["category"] == cat]
        p_cat = prov[prov["category"] == cat]
        p_all, p_me = _all_row(p_cat), _me_row(p_cat, me_code)
        tp = _safe(p_all["premium_cumulative"].iloc[0]) if len(p_all) else None
        mp = _safe(p_me["premium_cumulative"].iloc[0]) if len(p_me) else None
        prov_share = _pct(mp, tp)
        prov_yoy = _safe(p_me["yoy_pct"].iloc[0]) if len(p_me) else None

        for region in md.cities:
            g = d[d["region"] == region]
            if g.empty:
                continue
            a, m = _all_row(g), _me_row(g, me_code)
            rtp = _safe(a["premium_cumulative"].iloc[0]) if len(a) else None
            rmp = _safe(m["premium_cumulative"].iloc[0]) if len(m) else None
            share = _pct(rmp, rtp)
            yoy = _safe(m["yoy_pct"].iloc[0]) if len(m) else None
            if share is None or prov_share is None:
                continue
            gap = share - prov_share
            flags = []
            if gap < -0.5:
                flags.append("份额洼地")
            elif gap > 0.5:
                flags.append("份额优势")
            if yoy is not None and prov_yoy is not None:
                if yoy < prov_yoy - 1:
                    flags.append("增速落后")
                elif yoy > prov_yoy + 1:
                    flags.append("增速领先")
            # 大盘规模：相对全省地市平均
            all_city_sizes = [x for x in d.groupby("region")["premium_cumulative"].max().tolist()
                              if x is not None and not pd.isna(x)]
            big = bool(all_city_sizes) and rtp is not None and rtp >= (
                sum(all_city_sizes) / len(all_city_sizes))
            if big and gap < 0:
                flags.append("大市场低份额(重点机会)")
            rows.append({
                "险种类别": cat,
                "地市": region,
                "地市合计保费(万)": rtp,
                "我司保费(万)": rmp,
                "我司份额%": share,
                "全省份额%": prov_share,
                "份额差(pp)": gap,
                "我司同比%": yoy,
                "全省我司同比%": prov_yoy,
                "市场规模": "大" if big else "小",
                "诊断": "、".join(flags) if flags else "均衡",
            })
    out = pd.DataFrame(rows)
    if len(out):
        out = out.sort_values(["险种类别", "份额差(pp)"]).reset_index(drop=True)
    return out


def overview_stats(md: MarketData, me_code: str) -> dict:
    """前端摘要卡片数据。"""
    prov = md.province()
    cats = {}
    for cat in md.categories:
        d = prov[prov["category"] == cat]
        a, m = _all_row(d), _me_row(d, me_code)
        tp = _safe(a["premium_cumulative"].iloc[0]) if len(a) else None
        mp = _safe(m["premium_cumulative"].iloc[0]) if len(m) else None
        rank, _ = _rank(d, me_code)
        cats[cat] = {
            "行业累计保费": tp, "我司累计保费": mp,
            "我司份额": _pct(mp, tp),
            "我司同比": _safe(m["yoy_pct"].iloc[0]) if len(m) else None,
            "行业同比": _safe(a["yoy_pct"].iloc[0]) if len(a) else None,
            "我司赔付率": _safe(m["loss_ratio_pct"].iloc[0]) if len(m) else None,
            "我司排名": rank,
        }
    return {
        "报告期": md.report_month,
        "地市数": len(md.cities),
        "主体数": md.company_count,
        "险种类别数": len(md.categories),
        "数据行数": int(len(md.df)),
        "分表数": None,             # 由 pipeline 回填
        "分类": cats,
    }


def highlights(md: MarketData, me_code: str) -> list:
    """从诊断结果提炼 4~6 条可读结论。"""
    out = []
    stats = overview_stats(md, me_code)
    cats = stats["分类"]

    core = "全险种" if "全险种" in cats else (md.categories[0] if md.categories else None)
    if core and cats.get(core):
        c = cats[core]
        if c["我司份额"] is not None:
            rank_txt = f"，市场排名第 {c['我司排名']}" if c["我司排名"] else ""
            out.append(f"【{core}】全省累计保费 {c['行业累计保费']:,.2f} 万元，"
                       f"我司 {c['我司累计保费']:,.2f} 万元，份额 {c['我司份额']:.2f}%{rank_txt}。")

    shares = {k: v["我司份额"] for k, v in cats.items() if v["我司份额"] is not None}
    if shares:
        hi = max(shares, key=shares.get)
        lo = min(shares, key=shares.get)
        out.append(f"四大类中我司份额最高的是【{hi}】{shares[hi]:.2f}%，"
                   f"最低的是【{lo}】{shares[lo]:.2f}%。")

    diag = diagnose(md, me_code)
    if len(diag):
        has_yoy = bool(md.df["yoy_pct"].notna().any()) if "yoy_pct" in md.df else False
        n_low = int((diag["份额差(pp)"] < 0).sum())
        n_lag = int(diag["诊断"].astype(str).str.contains("增速落后").sum())
        if has_yoy:
            out.append(f"地市层面：{n_low} 个「地市×险种」组合份额低于全省均值，"
                       f"{n_lag} 个组合增速落后于全省我司水平。")
        else:
            out.append(f"地市层面：{n_low} 个「地市×险种」组合份额低于全省均值。")

        opp = diag[diag["诊断"].astype(str).str.contains("大市场低份额")]
        if len(opp):
            top = opp.nsmallest(3, "份额差(pp)")
            items = "、".join(f"{r['地市']}({r['险种类别']} {r['份额差(pp)']:+.2f}pp)"
                             for _, r in top.iterrows())
            out.append(f"重点机会（大盘且份额偏低）：{items}。")

        best = diag.nlargest(2, "份额差(pp)")
        if len(best):
            items = "、".join(f"{r['地市']}({r['险种类别']} {r['我司份额%']:.2f}%)"
                             for _, r in best.iterrows())
            out.append(f"相对优势地市：{items}。")

    for w in md.warnings[:2]:
        out.append("数据提示：" + w)
    return out
