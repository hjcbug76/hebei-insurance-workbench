# -*- coding: utf-8 -*-
"""县支（C3 县支机构报表）专题分析。

与 C1 的地市口径不同，本模块以「地市 + 区县」为最小单元，输出：
  1) 每个县区我司的份额与排名（全险种）
  2) 车险 / 农险 / 非农非车险 三个险种的县支排名
  3) 与主要竞争对手在各县区的胜负与差距
  4) 按缺口保费排序的机会县区

口径约定：省一级汇总口径不出现在本报告中；「其他」是行协表中
无法细分到具体区县的兜底单元，保留但不参与机会县区排序。
"""
from __future__ import annotations

from collections import OrderedDict

import pandas as pd

from .c1_loader import company_code, short_name
from .topic_html import CSS, _bars, _f, _tbl
from .topics import TopicResult

COUNTY_CATS = ["车险", "农险", "非农非车险"]
TOTAL_MARKERS = ("合计", "小计", "全省", "总计")
UNNAMED_COUNTY = "其他"


# ---------------------------------------------------------------- 读取
def load_county_frame(path: str, schema: dict) -> pd.DataFrame:
    """按外置规则读取宽表，返回县区×公司×险种的长表。"""
    from .universal import _read_sheets, _wide_records
    if "county" not in (schema.get("column_map") or {}):
        raise ValueError("规则缺少 county（区县列）映射，无法做县支口径分析。")
    sheets = _read_sheets(path, schema)
    if not sheets:
        raise ValueError("按规则未读到任何工作表。")
    recs, _diag = _wide_records(sheets, schema)
    if not recs:
        raise ValueError("按规则未解析出有效数据行。")
    df = pd.DataFrame(recs)

    def txt(v):
        if v is None:
            return ""
        if isinstance(v, float) and pd.isna(v):
            return ""
        return str(v).strip()

    for c in ("region", "county", "company_name", "category"):
        if c in df.columns:
            df[c] = df[c].map(txt)
        else:
            df[c] = ""
    df["county"] = df["county"].replace({"nan": "", "None": ""})
    df = df[df["county"] != ""]
    df = df[~df["county"].map(lambda s: any(k in s for k in TOTAL_MARKERS))]
    df = df[~df["company_name"].map(lambda s: any(k in s for k in TOTAL_MARKERS))]
    df = df[df["company_name"] != ""]
    for c in ("premium_cumulative", "premium_current"):
        df[c] = pd.to_numeric(df.get(c), errors="coerce")
    df["premium_cumulative"] = df["premium_cumulative"].fillna(0.0)
    df["premium_current"] = df["premium_current"].fillna(0.0)
    df["company_code"] = df["company_name"].map(company_code)
    return df.reset_index(drop=True)


# ---------------------------------------------------------------- 计算
def _aggregate(df: pd.DataFrame) -> pd.DataFrame:
    keys = ["region", "county", "category", "company_code"]
    g = (df.groupby(keys, as_index=False, dropna=False)
           .agg(company_name=("company_name", "first"),
                cum=("premium_cumulative", "sum"),
                cur=("premium_current", "sum"),
                n_rec=("premium_cumulative", "size")))
    g["cum"] = g["cum"].round(2)
    g["cur"] = g["cur"].round(2)
    k2 = ["region", "county", "category"]
    g["market"] = g.groupby(k2)["cum"].transform("sum")
    g = g[g["market"] > 0].copy()
    g["share"] = (g["cum"] / g["market"] * 100).round(4)
    # 只有实际有保费的主体参与排名；零保费的县区不给名次（避免并列 0 拿到虚高名次）
    g["rank"] = None
    pos = g[g["cum"] > 0]
    if len(pos):
        rk = (pos.groupby(k2)["cum"].rank(method="min", ascending=False)
              .fillna(0).astype(int))
        g.loc[rk.index, "rank"] = rk
    g["n_comp"] = g.groupby(k2)["cum"].transform(lambda s: int((s > 0).sum()))
    return g


def _totals(g: pd.DataFrame) -> pd.DataFrame:
    k2 = ["region", "county", "category"]
    return (g.groupby(k2, as_index=False)
             .agg(市场累计=("cum", "sum"), 主体数=("cum", lambda s: int((s > 0).sum()))))


def _leader(g: pd.DataFrame) -> pd.DataFrame:
    k2 = ["region", "county", "category"]
    order = g.sort_values(k2 + ["cum"], ascending=[True, True, True, False])
    first = order.groupby(k2, as_index=False).first()
    first = first[k2 + ["company_code", "company_name", "cum", "share"]]
    first = first.rename(columns={"company_code": "第一名代码",
                                  "company_name": "第一名公司",
                                  "cum": "第一名累计",
                                  "share": "第一名份额%"})
    return first


def _cr3(g: pd.DataFrame) -> pd.DataFrame:
    k2 = ["region", "county", "category"]
    order = g.sort_values(k2 + ["cum"], ascending=[True, True, True, False])
    top3 = (order.groupby(k2, as_index=False).head(3)
              .groupby(k2, as_index=False)["cum"].sum()
              .rename(columns={"cum": "前三累计"}))
    return top3


def _overview(g: pd.DataFrame, cat: str, me_code: str) -> pd.DataFrame:
    """单个险种的县区总览：大盘、我司、排名、第一名、CR3。"""
    t = g[g["category"] == cat]
    if t.empty:
        return pd.DataFrame()
    k2 = ["region", "county"]
    tot = _totals(t).rename(columns={"region": "地市", "county": "区县"})
    lead = _leader(t).rename(columns={"region": "地市", "county": "区县"})
    lead = lead.drop(columns=["category"], errors="ignore")
    cr3 = _cr3(t).rename(columns={"region": "地市", "county": "区县"})
    cr3 = cr3.drop(columns=["category"], errors="ignore")
    me = t[t["company_code"] == me_code][k2 + ["cum", "share", "rank"]]
    me = me.rename(columns={"region": "地市", "county": "区县",
                            "cum": "我司累计保费", "share": "我司份额%",
                            "rank": "我司排名"})
    out = tot.merge(me, on=["地市", "区县"], how="left")
    out = out.merge(lead, on=["地市", "区县"], how="left")
    out = out.merge(cr3, on=["地市", "区县"], how="left")
    out["我司累计保费"] = out["我司累计保费"].fillna(0.0)
    out["我司份额%"] = out["我司份额%"].fillna(0.0)
    out["前三合计份额%"] = (out["前三累计"] / out["市场累计"] * 100).round(2)
    out["距第一名(pp)"] = (out["第一名份额%"] - out["我司份额%"]).round(2)
    out["大盘规模排名"] = (out["市场累计"].rank(ascending=False, method="min")
                          .fillna(0).astype(int))
    out["是否我司有业务"] = ["是" if v > 0 else "否" for v in out["我司累计保费"]]
    out = out.rename(columns={"市场累计": "大盘累计保费", "主体数": "市场主体数"})
    cols = ["地市", "区县", "市场主体数", "大盘累计保费", "我司累计保费", "我司份额%",
            "我司排名", "第一名公司", "第一名份额%", "前三合计份额%",
            "距第一名(pp)", "大盘规模排名", "是否我司有业务"]
    out = out[[c for c in cols if c in out.columns]]
    out["我司排名"] = out["我司排名"].astype("Int64")
    out["大盘累计保费"] = out["大盘累计保费"].round(2)
    out["我司累计保费"] = out["我司累计保费"].round(2)
    out["第一名份额%"] = out["第一名份额%"].round(2)
    out = out.sort_values(["地市", "我司排名", "大盘累计保费"],
                          ascending=[True, True, False], na_position="last")
    return out.reset_index(drop=True)


def _rank_distribution(ov: pd.DataFrame) -> pd.DataFrame:
    """按地市汇总我司排名分布。"""
    rows = []
    for city, d in ov.groupby("地市", sort=True):
        r = pd.to_numeric(d["我司排名"], errors="coerce")
        n = len(d)
        rows.append({
            "地市": city,
            "县区数": int(n),
            "我司有业务县区": int((d["我司累计保费"] > 0).sum()),
            "排名第1的县区": int((r == 1).sum()),
            "进入前三的县区": int((r <= 3).sum()),
            "进入前五的县区": int((r <= 5).sum()),
            "排名10名以后": int((r > 10).sum()),
            "中位排名": float(r.median()) if r.notna().any() else None,
            "我司县均份额%": round(float(d["我司份额%"].mean()), 2),
            "我司份额最高县区": (d.nlargest(1, "我司份额%")["区县"].iloc[0]
                                 if len(d) else ""),
            "最高份额%": round(float(d["我司份额%"].max()), 2) if len(d) else None,
        })
    return pd.DataFrame(rows)


def _peer_tables(g: pd.DataFrame, me_code: str, peers: list):
    """对手份额透视 + 胜负汇总。"""
    t = g[g["category"] == "全险种"]
    if t.empty or not peers:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    base = t[t["company_code"] == me_code][["region", "county", "share", "market"]] \
        .rename(columns={"region": "地市", "county": "区县", "share": "我司份额%"})
    base = base.rename(columns={"market": "大盘累计保费"})
    wide = base.copy()
    detail_rows = []
    summary_rows = []
    for code in peers:
        if code == me_code:
            continue
        p = t[t["company_code"] == code][["region", "county", "share", "cum", "company_name"]]
        if p.empty:
            continue
        label = short_name(code, str(p["company_name"].iloc[0]))
        p = p.rename(columns={"region": "地市", "county": "区县", "share": label + "份额%"})
        wide = wide.merge(p[["地市", "区县", label + "份额%"]], on=["地市", "区县"], how="left")
        wide[label + "份额%"] = wide[label + "份额%"].fillna(0.0)
        d = wide[["地市", "区县", "我司份额%", label + "份额%"]].copy()
        d["差(我司-对手,pp)"] = (d["我司份额%"] - d[label + "份额%"]).round(2)
        d["对手"] = label
        detail_rows.append(d)
        gap = d["差(我司-对手,pp)"]
        worst = d.nsmallest(1, "差(我司-对手,pp)")
        best = d.nlargest(1, "差(我司-对手,pp)")
        summary_rows.append({
            "对手": label,
            "对手代码": code,
            "有业务县区": int((d[label + "份额%"] > 0).sum()),
            "我司领先县区": int((gap > 0).sum()),
            "我司落后县区": int((gap < 0).sum()),
            "持平县区": int((gap == 0).sum()),
            "我司胜率%": round(float((gap > 0).mean() * 100), 1),
            "平均差(pp)": round(float(gap.mean()), 2),
            "落后最多县区": ("%s·%s" % (worst["地市"].iloc[0], worst["区县"].iloc[0])
                             if len(worst) else ""),
            "落后最多(pp)": round(float(worst["差(我司-对手,pp)"].iloc[0]), 2) if len(worst) else None,
            "领先最多县区": ("%s·%s" % (best["地市"].iloc[0], best["区县"].iloc[0])
                             if len(best) else ""),
            "领先最多(pp)": round(float(best["差(我司-对手,pp)"].iloc[0]), 2) if len(best) else None,
        })
    summary = (pd.DataFrame(summary_rows).sort_values("平均差(pp)")
               .reset_index(drop=True) if summary_rows else pd.DataFrame())
    detail = (pd.concat(detail_rows, ignore_index=True) if detail_rows else pd.DataFrame())
    if len(detail):
        detail = detail.sort_values(["差(我司-对手,pp)", "地市"],
                                    ascending=[True, True]).reset_index(drop=True)
    return wide, summary, detail


def _opportunities(g: pd.DataFrame, me_code: str, top_k: int = 20) -> pd.DataFrame:
    """缺口保费 = 我司县均份额 × 该县大盘 − 我司保费（仅取正值）。"""
    rows = []
    for cat in ["全险种"] + COUNTY_CATS:
        t = g[g["category"] == cat]
        if t.empty:
            continue
        tot = t.groupby(["region", "county"], as_index=False)["cum"].sum() \
            .rename(columns={"cum": "market"})
        me = t[t["company_code"] == me_code][["region", "county", "cum"]] \
            .rename(columns={"cum": "me_cum"})
        m = tot.merge(me, on=["region", "county"], how="left")
        m["me_cum"] = m["me_cum"].fillna(0.0)
        m = m[m["county"] != UNNAMED_COUNTY]
        if not (m["market"] > 0).any() or m["me_cum"].sum() <= 0:
            continue
        target = m["me_cum"].sum() / m["market"].sum() * 100
        m["target_share"] = target
        m["me_share"] = m["me_cum"] / m["market"] * 100
        m["gap"] = (m["market"] * target / 100 - m["me_cum"]).round(2)
        m["险种"] = cat
        m = m[m["gap"] > 0].nlargest(top_k, "gap")
        rows.append(m[["险种", "region", "county", "market", "me_cum",
                       "me_share", "target_share", "gap"]])
    if not rows:
        return pd.DataFrame()
    out = pd.concat(rows, ignore_index=True)
    out = out.rename(columns={"region": "地市", "county": "区县", "market": "大盘累计保费",
                              "me_cum": "我司累计保费", "me_share": "我司份额%",
                              "target_share": "我司县均份额%", "gap": "缺口保费(万元)"})
    for c in ("大盘累计保费", "我司累计保费", "我司份额%", "我司县均份额%", "缺口保费(万元)"):
        out[c] = out[c].round(2)
    order = {"全险种": 0, "车险": 1, "农险": 2, "非农非车险": 3}
    out["_o"] = out["险种"].map(order).fillna(9)
    out = out.sort_values(["_o", "缺口保费(万元)"], ascending=[True, False]).drop(columns="_o")
    return out.reset_index(drop=True)


# ---------------------------------------------------------------- HTML
def _render_html(month: str, me_name: str, n_city: int, n_county: int,
                 ov: pd.DataFrame, dist: pd.DataFrame, cat_sum: pd.DataFrame,
                 peers_sum: pd.DataFrame, opp: pd.DataFrame,
                 top_n: int = 10) -> str:
    n_cover = int((ov["我司累计保费"] > 0).sum())
    r = pd.to_numeric(ov["我司排名"], errors="coerce")
    n1 = int((r == 1).sum())
    n3 = int((r <= 3).sum())
    n5 = int((r <= 5).sum())
    med = float(r.median()) if r.notna().any() else None
    n_back = int((r > 10).sum())
    me_share_avg = float(ov["我司份额%"].mean()) if len(ov) else 0.0

    out = [
        "<!DOCTYPE html><html lang='zh-CN'><head><meta charset='UTF-8'>",
        "<meta name='viewport' content='width=device-width,initial-scale=1.0'>",
        f"<title>{month} 县支市场竞争分析</title><style>{CSS}</style></head>",
        "<body><div class='page'>",
        "<header class='cover'><div class='kicker'>财险 · 县支机构（C3）专题分析</div>",
        f"<h1>县支市场竞争分析</h1>",
        f"<p class='sub'>以行协 C3 县支机构保费收入月报为基础，按 <strong>地市 + 区县</strong> 逐县展开，"
        f"呈现 <strong>{me_name}</strong> 在 {n_county} 个县区单元中的份额、排名，"
        f"以及与主要竞争对手的逐县胜负关系。</p>",
        "<div class='meta'>",
        f"<span>报告期 <b>{month}</b></span>",
        f"<span>覆盖 <b>{n_city}</b> 个地市 / <b>{n_county}</b> 个县区单元</span>",
        f"<span>生成时间 <b>{pd.Timestamp.now():%Y-%m-%d %H:%M}</b></span>",
        "</div></header>",
    ]

    # KPI
    out.append("<div class='kpi-grid'>")
    for v, label, cls in [
        (f"{n_county}", "县区单元（含“其他”兜底单元）", ""),
        (f"{n_cover}", "我司有业务的县区", ""),
        (f"{n3}", f"我司进入前三的县区（占比 {n3 / max(n_county, 1) * 100:.0f}%）", "gold"),
        (f"{med:.0f}" if med is not None else "—", "我司县区排名中位数", ""),
    ]:
        out.append(f"<div class='kpi'><div class='v {cls}'>{v}</div><div class='l'>{label}</div></div>")
    out.append("</div>")

    # 核心结论
    concl = []
    if n1 > 0:
        concl.append(f"全险种看，我司在 <b>{n1}</b> 个县区排名第 1，<b>{n3}</b> 个进入前三，"
                     f"<b>{n5}</b> 个进入前五；仍有 <b>{n_back}</b> 个县区排在 10 名以后。")
    else:
        concl.append(f"全险种看，我司暂无县区进入第 1，<b>{n3}</b> 个县区进入前三、"
                     f"<b>{n5}</b> 个进入前五；仍有 <b>{n_back}</b> 个县区排在 10 名以后。")
    concl.append(f"{n_county} 个县区单元中我司有业务 {n_cover} 个，"
                 f"县均份额 <b>{me_share_avg:.2f}%</b>，"
                 f"县区排名中位数第 <b>{med:.0f}</b> 名。" if med is not None else
                 f"{n_county} 个县区单元中我司有业务 {n_cover} 个，县均份额 {me_share_avg:.2f}%。")
    if len(cat_sum):
        best = cat_sum.sort_values("县均份额%", ascending=False).iloc[0]
        worst = cat_sum.sort_values("县均份额%").iloc[0]
        concl.append(f"分险种，我司【{best['险种']}】县均份额最高 <b>{best['县均份额%']:.2f}%</b>，"
                     f"【{worst['险种']}】最低 <b>{worst['县均份额%']:.2f}%</b>。")
    if len(peers_sum):
        p = peers_sum.iloc[0]
        concl.append(f"与主要对手相比，对【{p['对手']}】压力最大：{p['我司落后县区']} 个县区落后、"
                     f"平均差 {p['平均差(pp)']:+.2f}pp；其余对手见下表。")
    if len(opp):
        top = opp[opp["险种"] == "全险种"].head(3)
        if len(top):
            names = "、".join(f"{r0['地市']}·{r0['区县']}（{r0['缺口保费(万元)']:,.0f}）"
                             for _, r0 in top.iterrows())
            concl.append(f"全险种缺口最大的县区：{names} 万元。")
    out.append("<div class='callout'><span class='tag'>核心结论</span>")
    out.append("<ol>" + "".join(f"<li>{c}</li>" for c in concl) + "</ol></div>")

    # 一、排名全景
    out.append("<h2><span class='no'>01</span>我司县支排名全景</h2>")
    buckets = [("第1名", int((r == 1).sum())), ("第2-3名", int(((r > 1) & (r <= 3)).sum())),
               ("第4-5名", int(((r > 3) & (r <= 5)).sum())),
               ("第6-10名", int(((r > 5) & (r <= 10)).sum())),
               ("10名以后", int((r > 10).sum())),
               ("未进入（无业务）", int((ov["我司累计保费"] <= 0).sum()))]
    out.append(_bars([(k, v, f"{v} 个") for k, v in buckets],
                     me_key=None))
    out.append("<h3>排名最好的县区</h3>")
    best = ov[ov["我司累计保费"] > 0].nsmallest(top_n, "我司排名")
    out.append(_tbl(["地市", "区县", "我司排名", "份额%", "大盘累计", "第一名公司"],
                    [[x["地市"], x["区县"], f"{int(x['我司排名'])}", _f(x["我司份额%"]),
                      _f(x["大盘累计保费"], 0), x["第一名公司"]]
                     for _, x in best.iterrows()]))
    out.append("<h3>需要重点补强的县区</h3>")
    weak = ov[(ov["我司累计保费"] > 0)].nlargest(top_n, "我司排名")
    out.append(_tbl(["地市", "区县", "我司排名", "份额%", "距第一名(pp)", "第一名公司"],
                    [[x["地市"], x["区县"], f"{int(x['我司排名'])}", _f(x["我司份额%"]),
                      _f(x["距第一名(pp)"]), x["第一名公司"]]
                     for _, x in weak.iterrows()]))
    out.append("<h3>分地市排名分布</h3>")
    out.append(_tbl(["地市", "县区数", "有业务", "第1", "前3", "前5", "10名后", "中位排名", "县均份额%"],
                    [[x["地市"], x["县区数"], x["我司有业务县区"], x["排名第1的县区"],
                      x["进入前三的县区"], x["进入前五的县区"], x["排名10名以后"],
                      _f(x["中位排名"], 0), _f(x["我司县均份额%"])]
                     for _, x in dist.iterrows()], total_flags=None))

    # 二、分险种
    out.append("<h2><span class='no'>02</span>分险种县支表现</h2>")
    if len(cat_sum):
        out.append(_tbl(["险种", "县区数", "我司有业务", "进入前三", "中位排名", "县均份额%", "份额最高县区"],
                        [[x["险种"], x["县区数"], x["有业务县区"], x["进入前三"],
                          _f(x["中位排名"], 0), _f(x["县均份额%"]), x["最高份额县区"]]
                         for _, x in cat_sum.iterrows()]))
        out.append(_bars([(x["险种"], x["县均份额%"], f"{x['县均份额%']:.2f}%")
                          for _, x in cat_sum.iterrows()]))
    else:
        out.append("<p class='footnote'>本期数据未提供分险种列，仅输出全险种结果。</p>")

    # 三、对手
    out.append("<h2><span class='no'>03</span>与主要竞争对手的逐县对比</h2>")
    if len(peers_sum):
        out.append("<p>下表按「我司份额 − 对手份额」统计：领先县区即我司在该县份额高于对手，"
                   "落后县区反之（我司份额为 0 的县区一律计入落后，这正是补空白的主战场）；"
                   "平均差为负表示整体处于劣势。</p>")
        out.append(_tbl(["对手", "有业务县区", "我司领先", "我司落后", "胜率%", "平均差(pp)",
                         "落后最多县区", "落后(pp)", "领先最多县区"],
                        [[x["对手"], x["有业务县区"], x["我司领先县区"], x["我司落后县区"],
                          _f(x["我司胜率%"], 1), _f(x["平均差(pp)"]),
                          x["落后最多县区"], _f(x["落后最多(pp)"]), x["领先最多县区"]]
                         for _, x in peers_sum.iterrows()]))
        out.append(_bars([(x["对手"], abs(x["平均差(pp)"]), f"{x['平均差(pp)']:+.2f}pp")
                          for _, x in peers_sum.iterrows()]))
    else:
        out.append("<p class='footnote'>配置的对手代码在本期数据中均未出现。</p>")

    # 四、机会县区
    out.append("<h2><span class='no'>04</span>机会县区（按缺口保费排序）</h2>")
    if len(opp):
        top = opp[opp["险种"] == "全险种"].head(15)
        out.append("<p>缺口保费 = 我司在该险种的县均份额 × 县区大盘 − 我司实际保费；"
                   "数值越大，说明按我司平均水平该县仍有越多可争取空间。已剔除“其他”兜底单元。</p>")
        out.append(_tbl(["地市", "区县", "大盘累计", "我司累计", "我司份额%", "县均份额%", "缺口(万元)"],
                        [[x["地市"], x["区县"], _f(x["大盘累计保费"], 0), _f(x["我司累计保费"], 0),
                          _f(x["我司份额%"]), _f(x["我司县均份额%"]),
                          _f(x["缺口保费(万元)"], 0)]
                         for _, x in top.iterrows()]))
        out.append(_bars([(f"{x['区县']}", x["缺口保费(万元)"], f"{x['缺口保费(万元)']:,.0f}")
                          for _, x in top.head(10).iterrows()]))
        other = opp[opp["险种"] != "全险种"].groupby("险种").head(5)
        if len(other):
            out.append("<h3>分险种机会县区（各取前 5）</h3>")
            out.append(_tbl(["险种", "地市", "区县", "我司份额%", "县均份额%", "缺口(万元)"],
                            [[x["险种"], x["地市"], x["区县"], _f(x["我司份额%"]),
                              _f(x["我司县均份额%"]), _f(x["缺口保费(万元)"], 0)]
                             for _, x in other.iterrows()]))
    else:
        out.append("<p class='footnote'>没有可计算缺口的县区。</p>")

    out.append("<h2><span class='no'>05</span>口径说明</h2>")
    out.append("<ul>")
    out.append("<li><b>数据来源</b>：行协 C3《财产险公司县支机构保费收入月度报表》，"
               "按 3 行表头还原，县支数据按「地市 + 区县 + 公司 + 险种」汇总。</li>")
    out.append("<li><b>排除项</b>：源表内每家公司每个地市的「XX合计 / 小计」行已剔除，避免重复计数。</li>")
    out.append("<li><b>“其他”单元</b>：源表无法拆分到具体区县的部分归入“其他”，"
               "计入排名与份额，但不参与机会县区排序。</li>")
    out.append("<li><b>口径</b>：本报告只做县支维度，不输出省一级汇总；"
               "份额 = 我司累计保费 ÷ 该县区同险种全部主体累计保费。</li>")
    out.append("<li><b>缺失指标</b>：C3 表不含赔款与同比，故本报告不涉及赔付率与增速。</li>")
    out.append("</ul>")
    out.append(f"<footer>数据来源：{month} 行协 C3 县支机构保费收入月报　|　"
               f"生成：{pd.Timestamp.now():%Y-%m-%d %H:%M}　|　本报告为内部经营分析材料</footer>")
    out.append("</div></body></html>")
    return "".join(out)


# ---------------------------------------------------------------- 入口
def build_county(path: str, schema: dict, report_month: str,
                 me_code: str, me_name: str, peers: list,
                 top_n: int = 10) -> TopicResult:
    df = load_county_frame(path, schema)
    g = _aggregate(df)
    if g.empty:
        raise ValueError("县支数据为空，无法生成县支专题。")
    ov = _overview(g, "全险种", me_code)
    dist = _rank_distribution(ov)

    cat_rows = []
    for cat in COUNTY_CATS:
        o = _overview(g, cat, me_code)
        if o.empty:
            continue
        r = pd.to_numeric(o["我司排名"], errors="coerce")
        cat_rows.append({
            "险种": cat,
            "县区数": int(len(o)),
            "有业务县区": int((o["我司累计保费"] > 0).sum()),
            "进入前三": int((r <= 3).sum()),
            "排名第1": int((r == 1).sum()),
            "中位排名": float(r.median()) if r.notna().any() else None,
            "县均份额%": round(float(o["我司份额%"].mean()), 2),
            "最高份额县区": (o.nlargest(1, "我司份额%")["区县"].iloc[0] if len(o) else ""),
            "最高份额%": round(float(o["我司份额%"].max()), 2) if len(o) else None,
            "最低份额县区": (o.nsmallest(1, "我司份额%")["区县"].iloc[0] if len(o) else ""),
        })
    cat_sum = pd.DataFrame(cat_rows)

    cat_parts = []
    for cat in COUNTY_CATS:
        o = _overview(g, cat, me_code)
        if not o.empty:
            o.insert(0, "险种", cat)
            cat_parts.append(o)
    cat_detail = (pd.concat(cat_parts, ignore_index=True) if cat_parts else pd.DataFrame())

    wide, peers_sum, peers_detail = _peer_tables(g, me_code, peers)
    opp = _opportunities(g, me_code, top_k=20)

    detail = g[["region", "county", "category", "company_code", "company_name",
                "cum", "cur", "share", "rank", "n_comp"]].copy()
    detail = detail.rename(columns={
        "region": "地市", "county": "区县", "category": "险种",
        "company_code": "公司代码", "company_name": "公司",
        "cum": "累计保费", "cur": "当期保费",
        "share": "份额%", "rank": "县内排名", "n_comp": "市场主体数"})
    detail["是否我司"] = ["★" if c == me_code else "" for c in detail["公司代码"]]
    detail = detail.drop(columns=["公司代码"])
    detail = detail.sort_values(["地市", "区县", "险种", "县内排名"]).reset_index(drop=True)

    note = pd.DataFrame([
        {"项目": "报告口径", "内容": "县支维度（地市 + 区县），不输出省一级汇总"},
        {"项目": "数据来源", "内容": "行协 C3 财产险公司县支机构保费收入月度报表"},
        {"项目": "识别规则", "内容": "%s（%s）" % (schema.get("name"), schema.get("schema_id"))},
        {"项目": "报告期", "内容": report_month},
        {"项目": "县区单元", "内容": "共 %d 个（含 12 市无法细分到区县的“其他”单元）"
                                   % int(df.drop_duplicates(["region", "county"]).shape[0])},
        {"项目": "保费口径", "内容": "本年累计保费（万元）；当期保费仅作参考"},
        {"项目": "份额算法", "内容": "我司累计保费 ÷ 该县区同险种全部主体累计保费"},
        {"项目": "县均份额", "内容": "各县区份额的算术平均（与加权后的全省份额不同，仅用于横向比较县区）"},
        {"项目": "排名算法", "内容": "县区内按累计保费降序，并列取最小名次；零保费县区不排名"},
        {"项目": "缺口算法", "内容": "我司县均份额 × 县区大盘 − 我司实际保费，仅取正值"},
        {"项目": "缺失指标", "内容": "C3 表不含赔款与同比，故无赔付率与增速"},
        {"项目": "我司主体", "内容": me_name},
    ])

    sheets = OrderedDict()
    sheets["0_口径说明"] = note
    if len(ov):
        sheets["1_县支总览_全险种"] = ov
    if len(dist):
        sheets["2_分地市排名分布"] = dist
    if len(cat_sum):
        sheets["3_分险种县支汇总"] = cat_sum
    if len(cat_detail):
        sheets["4_分险种县支明细"] = cat_detail
    if len(wide):
        sheets["5_对手份额对比_全险种"] = wide.round(2)
    if len(peers_sum):
        sheets["6_对手胜负汇总"] = peers_sum
    if len(peers_detail):
        sheets["7_对手差距明细"] = peers_detail
    if len(opp):
        sheets["8_机会县区"] = opp
    sheets["9_县支全量明细"] = detail

    # ---- 汇总指标与结论 ----
    r = pd.to_numeric(ov["我司排名"], errors="coerce")
    n_county = int(len(ov))
    n_cover = int((ov["我司累计保费"] > 0).sum())
    summary = {
        "口径": "县支（地市+区县）",
        "县区数": n_county,
        "我司有业务县区": n_cover,
        "排名第1县区": int((r == 1).sum()),
        "进入前三县区": int((r <= 3).sum()),
        "进入前五县区": int((r <= 5).sum()),
        "排名10名以后": int((r > 10).sum()),
        "县区中位排名": (float(r.median()) if r.notna().any() else None),
        "县均份额%": round(float(ov["我司份额%"].mean()), 2) if n_county else None,
        "机会县区数": int(len(opp)),
        "全险种缺口合计(万元)": (round(float(opp[opp["险种"] == "全险种"]["缺口保费(万元)"].sum()), 2)
                            if len(opp) else 0.0),
        "分险种县支": [{
            "险种": str(x["险种"]),
            "县区数": int(x["县区数"]),
            "有业务县区": int(x["有业务县区"]),
            "进入前三": int(x["进入前三"]),
            "中位排名": (round(float(x["中位排名"]), 1)
                       if x["中位排名"] is not None and x["中位排名"] == x["中位排名"] else None),
            "县均份额": round(float(x["县均份额%"]), 2),
        } for _, x in cat_sum.iterrows()],
    }

    hl = []
    hl.append(f"县支口径：覆盖 {ov['地市'].nunique()} 个地市、{n_county} 个县区单元，"
              f"我司在其中 {n_cover} 个有业务。")
    hl.append(f"全险种我司在 {int((r == 1).sum())} 个县区排名第 1、"
              f"{int((r <= 3).sum())} 个进入前三、{int((r <= 5).sum())} 个进入前五，"
              f"县区排名中位数第 {r.median():.0f} 名。")
    if len(cat_sum):
        best = cat_sum.sort_values("县均份额%", ascending=False).iloc[0]
        worst = cat_sum.sort_values("县均份额%").iloc[0]
        hl.append(f"分险种县均份额：{best['险种']} {best['县均份额%']:.2f}% 最高，"
                  f"{worst['险种']} {worst['县均份额%']:.2f}% 最低。")
    if len(peers_sum):
        hard = peers_sum.iloc[0]
        easy = peers_sum.iloc[-1]
        hl.append(f"对手对比：对{hard['对手']}落后 {hard['我司落后县区']} 个县区"
                  f"（平均 {hard['平均差(pp)']:+.2f}pp），对{easy['对手']}领先 "
                  f"{easy['我司领先县区']} 个县区（平均 {easy['平均差(pp)']:+.2f}pp）。")
    if len(opp):
        top = opp[opp["险种"] == "全险种"].head(3)
        names = "、".join(f"{x['地市']}·{x['区县']}" for _, x in top.iterrows())
        hl.append(f"全险种缺口最大的县区：{names}，"
                  f"合计缺口 {opp[opp['险种'] == '全险种']['缺口保费(万元)'].sum():,.0f} 万元。")

    html = _render_html(report_month, me_name, int(ov["地市"].nunique()), n_county,
                        ov, dist, cat_sum, peers_sum, opp, top_n=top_n)

    return TopicResult(key="county", name="县支市场竞争分析",
                       sheets=sheets, summary=summary, highlights=hl, html=html)
