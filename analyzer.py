# -*- coding: utf-8 -*-
"""分析引擎：统一以合计行为分母，计算份额 / 同比 / 排名 / CR5 / 新能源结构 / 强弱诊断 / 可读结论。

v3.0：周期动态化（周版 周/月/年，月版 月/年，去掉周维度）；缺口在月版无同期列时
      用同比反推并在来源中标注；新增平台运营 / 渠道结构 / 燃油车 / 分车型分析块。
"""
from __future__ import annotations

import os

import pandas as pd

import config as C

W = 10000.0  # 元 -> 万元


def _v(x):
    return None if x is None or (isinstance(x, float) and x != x) else float(x)


def _wan(x):
    x = _v(x)
    return None if x is None else x / W


def _pct(a, b):
    a, b = _v(a), _v(b)
    return None if a is None or b in (None, 0) else a / b * 100.0


def _total(df: pd.DataFrame, prov=True):
    m = df[df["is_total"]]
    if prov:
        m = m[m["is_prov"]]
    return m.iloc[0] if len(m) else None


def _me(df: pd.DataFrame, city="zz全省"):
    m = df[(df["company"] == C.ME_FULL) & (df["city"] == city)]
    return m.iloc[0] if len(m) else None


def _detail(df: pd.DataFrame, prov=True):
    m = df[~df["is_total"]]
    if prov:
        m = m[m["is_prov"]]
    return m


def _rank(df: pd.DataFrame, col: str, company: str = C.ME_FULL, prov: bool = True):
    d = _detail(df, prov=prov)[["short", col]].dropna(subset=[col]).sort_values(col, ascending=False)
    names = d["short"].tolist()
    return (names.index(C.COMPANY_SHORT.get(company, company)) + 1) if C.COMPANY_SHORT.get(company, company) in names else None


def _money(d, key):
    return _wan(d[key]) if d is not None and key in d else None


def analyze(data: dict) -> dict:
    qd, bk, qb, ry = data["qd"], data["bk"], data["qb"], data["ry"]
    periods = data.get("periods", C.PERIODS_W)
    cur = data.get("cur", C.CUR_W)
    pdesc = data.get("period_desc", C.PERIOD_DESC_W)
    version = data.get("version", "weekly")
    R = {"interval": data["interval"], "notes": data["notes"], "source": data["source"],
         "version": version, "periods": periods, "cur": cur, "period_desc": pdesc}

    # ================= 1. 市场总览 =================
    tot = _total(qd)
    mkt = []
    for _, r in _detail(qd).iterrows():
        rec = {"公司": r["short"], "全称": r["company"]}
        for p in periods:
            rec[f"{p}保费(万)"] = _wan(r[f"prem_{p}"])
            rec[f"{p}同期(万)"] = _wan(r[f"last_{p}"])
            rec[f"{p}同比%"] = None if _v(r[f"yoy_{p}"]) is None else _v(r[f"yoy_{p}"]) * 100
        mkt.append(rec)
    mkt = pd.DataFrame(mkt)
    for p in periods:
        mkt[f"{p}排名"] = mkt[f"{p}保费(万)"].rank(ascending=False, method="min")
        mkt[f"{p}排名"] = mkt[f"{p}排名"].apply(lambda x: int(x) if pd.notna(x) else None)
        t = _wan(tot[f"prem_{p}"]) if tot is not None else None
        mkt[f"{p}份额%"] = mkt[f"{p}保费(万)"] / t * 100 if t else None
    mkt = mkt.sort_values("年保费(万)", ascending=False).reset_index(drop=True)
    R["market"] = mkt
    R["market_total"] = {p: {"本期": _money(tot, f"prem_{p}"), "同期": _money(tot, f"last_{p}"),
                              "同比%": (_v(tot[f"yoy_{p}"]) * 100 if tot is not None and _v(tot[f"yoy_{p}"]) is not None else None)}
                         for p in periods}
    R["cr5"] = float(mkt.nlargest(5, "年保费(万)")["年份额%"].sum()) if len(mkt) >= 5 else None
    R["n_company"] = len(mkt)

    # ================= 2. 我司 KPI =================
    me = _me(qd)
    me_kpi = {}
    for p in periods:
        me_kpi[p] = {
            "保费(万)": _money(me, f"prem_{p}"),
            "份额%": _pct(me[f"prem_{p}"] if me is not None else None, tot[f"prem_{p}"] if tot is not None else None),
            "同比%": (_v(me[f"yoy_{p}"]) * 100 if me is not None and _v(me[f"yoy_{p}"]) is not None else None),
            "排名": _rank(qd, f"prem_{p}"),
        }
    R["me_kpi"] = me_kpi

    # ================= 3. 地市竞争 =================
    city_rows = []
    for city in C.CITY_DISPLAY:
        t = _total(qd[qd["city"] == city], prov=False)
        m = _me(qd, city)
        rec = {"地市": city}
        for p in periods:
            tp, mp = _money(t, f"prem_{p}"), _money(m, f"prem_{p}")
            rec[f"大盘_{p}"], rec[f"我司_{p}"] = tp, mp
            rec[f"份额_{p}"] = _pct(mp, tp)
            rec[f"同比_{p}"] = (_v(m[f"yoy_{p}"]) * 100 if m is not None and _v(m[f"yoy_{p}"]) is not None else None)
            rec[f"排名_{p}"] = _rank(qd[qd["city"] == city], f"prem_{p}", prov=False) if t is not None else None
        city_rows.append(rec)
    city_df = pd.DataFrame(city_rows).sort_values("大盘_年", ascending=False).reset_index(drop=True)
    R["city"] = city_df

    city_peers = []
    for city in C.CITY_DISPLAY:
        d = qd[(qd["city"] == city) & (~qd["is_total"])].dropna(subset=["prem_年"])
        top = d.nlargest(3, "prem_年")
        t = _total(qd[qd["city"] == city], prov=False)
        tp = _money(t, "prem_年") if t is not None else None
        for _, r in top.iterrows():
            city_peers.append({"地市": city, "公司": r["short"], "保费(万)": _wan(r["prem_年"]),
                               "份额%": _pct(r["prem_年"], t["prem_年"]) if t is not None else None,
                               "我司": r["company"] == C.ME_FULL})
        m = _me(qd, city)
        if m is not None and m["short"] not in top["short"].tolist():
            city_peers.append({"地市": city, "公司": m["short"], "保费(万)": _money(m, "prem_年"),
                               "份额%": _pct(m["prem_年"], t["prem_年"]) if t is not None else None, "我司": True})
    R["city_peers"] = pd.DataFrame(city_peers)

    # ================= 4. 新能源分析 =================
    btot, bme = _total(bk), _me(bk)
    ne = {}
    for p in periods:
        ne_sum = _money(btot, f"bk_新能源_sum_{p}")
        nne_sum = _money(btot, f"bk_非新能源_sum_{p}")
        me_ne = _money(bme, f"bk_新能源_sum_{p}")
        me_nne = _money(bme, f"bk_非新能源_sum_{p}")
        ne[p] = {
            "市场新能源(万)": ne_sum, "市场非新能源(万)": nne_sum,
            "市场新能源占比%": _pct(ne_sum, (ne_sum or 0) + (nne_sum or 0)),
            "我司新能源(万)": me_ne, "我司非新能源(万)": me_nne,
            "我司新能源占比%": _pct(me_ne, (me_ne or 0) + (me_nne or 0)),
            "市场新能源同比%": _weighted_yoy(btot, "新能源", p),
            "市场非新能源同比%": _weighted_yoy(btot, "非新能源", p),
        }
    R["ne"] = ne

    seg_rows = []
    for eng in ["非新能源", "新能源"]:
        for seg in C.SEGMENTS:
            key = f"bk_{eng}_{seg}"
            curv = _money(btot, key + "_" + cur)
            yoy = _v(btot[key + "_yoy_" + cur]) if btot is not None else None
            seg_rows.append({"能源": eng, "板块": C.SEGMENT_LABEL[seg],
                             "本期保费(万)": curv, "同比%": None if yoy is None else yoy * 100})
    R["seg"] = pd.DataFrame(seg_rows)

    city_ne = []
    for city in C.CITY_DISPLAY:
        t = _total(bk[bk["city"] == city], prov=False)
        rec = {"地市": city}
        for p in periods:
            n = _money(t, f"bk_新能源_sum_{p}") if t is not None else None
            nn = _money(t, f"bk_非新能源_sum_{p}") if t is not None else None
            rec[f"新能源占比_{p}"] = _pct(n, (n or 0) + (nn or 0))
            rec[f"新能源保费_{p}"] = n
        city_ne.append(rec)
    cne = pd.DataFrame(city_ne)
    for p in periods:
        cne[f"排名_{p}"] = cne[f"新能源占比_{p}"].rank(ascending=False, method="min")
        cne[f"排名_{p}"] = cne[f"排名_{p}"].apply(lambda x: int(x) if pd.notna(x) else None)
    R["city_ne"] = cne.sort_values("新能源占比_年", ascending=False).reset_index(drop=True)

    comp_ne = []
    for _, r in _detail(bk).iterrows():
        comp_ne.append({"公司": r["short"], "新能源保费(万)": _wan(r["bk_新能源_sum_年"]),
                        "非新能源保费(万)": _wan(r["bk_非新能源_sum_年"]),
                        "新能源占比%": _pct(r["bk_新能源_sum_年"],
                                         (r["bk_新能源_sum_年"] or 0) + (r["bk_非新能源_sum_年"] or 0))})
    cne2 = pd.DataFrame(comp_ne).dropna(subset=["新能源保费(万)"]).sort_values("新能源保费(万)", ascending=False).reset_index(drop=True)
    cne2["排名"] = range(1, len(cne2) + 1)
    R["comp_ne"] = cne2

    # ================= 5. 定价系数 =================
    price_rows, price_year = [], {}
    for p in periods:
        for eng in ["全车型", "非新能源", "新能源"]:
            for sub in C.PRICE_SUB:
                mkv = _v(tot[f"price_{eng}_{sub}_{p}"]) if tot is not None else None
                mev = _v(me[f"price_{eng}_{sub}_{p}"]) if me is not None else None
                price_rows.append({"期间": p, "能源": eng, "车型": sub,
                                   "市场定价系数": mkv, "我司定价系数": mev,
                                   "差异": (mev - mkv if mev is not None and mkv is not None else None)})
                if p == "年" and eng == "全车型" and sub == "整体":
                    price_year["市场"], price_year["我司"] = mkv, mev
    R["price"], R["price_year"] = pd.DataFrame(price_rows), price_year

    # ================= 6. 家用车结构 =================
    hs = []
    for p in periods:
        for eng in ["全部", "新能源", "非新能源"]:
            jx = _money(tot, f"jx_{eng}_{p}") if tot is not None else None
            sy = _money(tot, f"sy_{eng}_{p}") if tot is not None else None
            hs.append({"期间": pdesc.get(p, p), "口径": eng, "交强险(万)": jx, "商业险(万)": sy,
                       "交强险占比%": _pct(jx, (jx or 0) + (sy or 0))})
    R["house"] = pd.DataFrame(hs)

    # ================= 7. 起保 vs 签单 =================
    qbt, qbm = _total(qb), _me(qb)
    qb_rows = []
    for p in periods:
        qb_rows.append({"期间": pdesc.get(p, p),
                        "签单保费(万)": _money(tot, f"prem_{p}"), "起保保费(万)": _money(qbt, f"qb_{p}"),
                        "起保同比%": (_v(qbt[f"qb_yoy_{p}"]) * 100 if qbt is not None and _v(qbt[f"qb_yoy_{p}"]) is not None else None),
                        "我司起保(万)": _money(qbm, f"qb_{p}"),
                        "我司起保份额%": _pct(qbm[f"qb_{p}"] if qbm is not None else None, qbt[f"qb_{p}"] if qbt is not None else None)})
    R["qb"] = pd.DataFrame(qb_rows)

    # ================= 8. 强弱诊断（份额水平 × 同比趋势）=================
    prov_share_年 = me_kpi["年"]["份额%"]
    yoy_all = city_df["同比_年"].dropna()
    med_yoy = yoy_all.median() if len(yoy_all) else 0.0
    diag = []
    for _, r in city_df.iterrows():
        gap = (r["份额_年"] - prov_share_年) if (r["份额_年"] is not None and prov_share_年 is not None) else None
        yoy = r["同比_年"] if "同比_年" in r else None
        level = ("份额洼地" if gap < -0.5 else ("份额优势" if gap > 0.5 else "份额中游")) if gap is not None else "份额未知"
        if yoy is None or yoy != yoy:
            trend = "趋势未知"
        elif yoy <= min(-5.0, med_yoy - 5):
            trend = "快速失速"
        elif yoy < med_yoy - 2:
            trend = "增长落后"
        elif yoy >= med_yoy + 2:
            trend = "增长领先"
        else:
            trend = "趋势平稳"
        if level == "份额优势" and trend in ("快速失速", "增长落后"):
            verdict = "高份额但失速→止血"
        elif level == "份额优势" and trend == "增长领先":
            verdict = "份额优势且向好→巩固"
        elif level == "份额优势":
            verdict = "份额优势→守住"
        elif level == "份额洼地" and trend in ("快速失速", "增长落后"):
            verdict = "份额洼地且失速→攻坚"
        elif level == "份额洼地" and trend == "增长领先":
            verdict = "份额洼地但改善→加码"
        elif level == "份额洼地":
            verdict = "份额洼地→深耕"
        elif trend == "快速失速":
            verdict = "中游但失速→预警"
        else:
            verdict = "均衡"
        cne_p = cne[cne["地市"] == r["地市"]]
        ne_share_city = cne_p["新能源占比_年"].iloc[0] if len(cne_p) else None
        ne_gap = (ne_share_city - ne["年"]["市场新能源占比%"]) if (ne_share_city is not None and ne["年"]["市场新能源占比%"] is not None) else None
        if ne_gap is not None and ne_gap < -2:
            verdict += "、新能源渗透落后"
        diag.append({"地市": r["地市"], "大盘(万)": r["大盘_年"], "我司保费(万)": r["我司_年"],
                     "我司份额%": r["份额_年"], "全省份额%": prov_share_年, "份额差(pp)": gap,
                     "我司同比%": yoy, "趋势": trend, "排名": r["排名_年"],
                     "新能源占比%": ne_share_city, "新能源差(pp)": ne_gap, "诊断": verdict})
    diag = pd.DataFrame(diag).sort_values("份额差(pp)").reset_index(drop=True)
    R["diag"] = diag

    dd = diag.dropna(subset=["我司同比%"]).sort_values("我司同比%")
    alerts = []
    for _, r in dd.head(3).iterrows():
        alerts.append({"地市": r["地市"], "我司同比%": r["我司同比%"], "份额%": r["我司份额%"],
                       "份额差(pp)": r["份额差(pp)"], "诊断": r["诊断"],
                       "研判": ("高份额市场失守，优先止血" if (r["份额差(pp)"] or 0) > 0.5 else "份额偏低且下滑，需攻坚")})
    R["alerts"] = alerts

    R = _enrich(R, data)
    R["trend"] = _build_trend(R, data)
    R["highlights"] = _highlights(R)
    return R


def _weighted_yoy(total_row, eng, p):
    """合计口径同比 = Σ(本期-同期)/Σ同期，以同期作权重（避免高估）。"""
    if total_row is None:
        return None
    num, den = 0.0, 0.0
    for seg in C.SEGMENTS:
        y = _v(total_row[f"bk_{eng}_{seg}_yoy_{p}"])
        curv = _v(total_row[f"bk_{eng}_{seg}_{p}"])
        if y is not None and curv is not None and (1 + y) != 0:
            prev = curv / (1 + y)
            num += (curv - prev)
            den += prev
    return num / den * 100 if den else None


def _gap_amount(cur, yoy, last=None):
    """缺口金额（万元）。优先源表同期直减；无同期列才用同比反推。"""
    cur, yoy, last = _v(cur), _v(yoy), _v(last)
    if cur is None:
        return None
    if last is not None:
        return cur - last
    if yoy is None or (1 + yoy) <= 0:
        return None
    return cur - cur / (1 + yoy)


def _enrich(R: dict, data: dict) -> dict:
    qd, bk = data["qd"], data["bk"]
    periods, cur, version = R["periods"], R["cur"], R["version"]
    tot, btot, bme = _total(qd), _total(bk), _me(bk)
    me, mkt = _me(qd), R["market"]
    direct_last = version == "weekly"  # 周版签单表有同期直读列

    # ---------- A. 板块缺口量化（我司，年口径）----------
    seg_gap = []
    for eng in ["非新能源", "新能源"]:
        for seg in C.SEGMENTS:
            key = f"bk_{eng}_{seg}"
            curv = _money(bme, key + "_年")
            last = _money(bme, key + "_last_年")
            yoy = _v(bme[key + "_yoy_年"]) if bme is not None else None
            mk_yoy = _v(btot[key + "_yoy_年"]) if btot is not None else None
            seg_gap.append({
                "能源": eng, "板块": C.SEGMENT_LABEL[seg], "我司本期(万)": curv,
                "同期(万)": (last if last is not None else
                           (curv / (1 + yoy) if curv is not None and yoy is not None and (1 + yoy) > 0 else None)),
                "缺口(万)": _gap_amount(curv, yoy, last),
                "我司同比%": (yoy * 100 if yoy is not None else None),
                "市场同比%": (mk_yoy * 100 if mk_yoy is not None else None),
                "跑输市场(pp)": ((yoy - mk_yoy) * 100 if yoy is not None and mk_yoy is not None else None),
            })
    sg = pd.DataFrame(seg_gap).dropna(subset=["缺口(万)"]).sort_values("缺口(万)").reset_index(drop=True)
    R["seg_gap"] = sg
    loss = sg[sg["缺口(万)"] < 0]["缺口(万)"].sum()
    gain = sg[sg["缺口(万)"] > 0]["缺口(万)"].sum()
    R["gap_summary"] = {"失血合计(万)": loss, "对冲增量(万)": gain, "净缺口(万)": loss + gain}

    # ---------- B. 追赶节奏 ----------
    me_year = R["me_kpi"]["年"]
    mkt_yoy_year = R["market_total"]["年"]["同比%"]
    cur_me = me_year["保费(万)"]
    prev_me_direct = _money(me, "last_年")
    if prev_me_direct is not None:
        sign_gap = cur_me - prev_me_direct
        src = "签单口径表 · 本期−源表同期（直减）"
    else:
        sign_gap = _gap_amount(cur_me, (me_year["同比%"] / 100 if me_year["同比%"] is not None else None))
        src = "签单口径表 · 本期−同比反推同期（月版源表无同期列，反推值）"
    R["sign_gap"] = {"本期(万)": cur_me, "同期(万)": prev_me_direct, "净减(万)": sign_gap,
                     "同比%": me_year["同比%"], "来源": src, "同期直读": direct_last}

    need = None
    if cur_me is not None and me_year["同比%"] is not None and mkt_yoy_year is not None:
        prev_me = prev_me_direct if prev_me_direct is not None else cur_me / (1 + me_year["同比%"] / 100)
        need = prev_me * (1 + mkt_yoy_year / 100) - cur_me
    weeks_left = 8 if version == "monthly" else 6
    cur_prem = R["me_kpi"][cur]["保费(万)"]
    R["catchup"] = {"追平需新增(万)": need, "剩余周数": weeks_left,
                    "周均需增(万)": (need / weeks_left if need is not None else None),
                    "占当前周保费%": ((need / weeks_left) / cur_prem * 100 if need is not None and cur_prem else None)}

    # ---------- C. 新能源补齐 ----------
    ne_year = R["ne"]["年"]
    me_ne_share, mkt_ne_share = ne_year["我司新能源占比%"], ne_year["市场新能源占比%"]
    ne_add = cur_me * (mkt_ne_share - me_ne_share) / 100 if (me_ne_share is not None and mkt_ne_share is not None and cur_me) else None
    R["ne_catchup"] = {"我司NE渗透%": me_ne_share, "市场NE渗透%": mkt_ne_share,
                       "缺口pp": (mkt_ne_share - me_ne_share if me_ne_share is not None and mkt_ne_share is not None else None),
                       "可增保费(万)": ne_add, "增幅%": (ne_add / cur_me * 100 if ne_add is not None and cur_me else None)}

    # ---------- D. 四象限 ----------
    mkt_yoy = mkt_yoy_year
    t_prev = R["market_total"]["年"]["同期"]
    if t_prev is None:
        t_cur, ty = R["market_total"]["年"]["本期"], mkt_yoy_year
        t_prev = t_cur / (1 + ty / 100) if (t_cur is not None and ty is not None and (1 + ty / 100) > 0) else None
    qd_rows = []
    for _, r in mkt.iterrows():
        share, yoy, curv = r["年份额%"], r["年同比%"], r["年保费(万)"]
        prev = r["年同期(万)"]
        if prev is None and curv is not None and yoy is not None and (1 + yoy / 100) > 0:
            prev = curv / (1 + yoy / 100)
        prev_share = (prev / t_prev * 100) if (prev is not None and t_prev) else None
        dshare = (share - prev_share) if (share is not None and prev_share is not None) else None
        up = (dshare >= 0) if dshare is not None else None
        win = (yoy >= mkt_yoy) if (yoy is not None and mkt_yoy is not None) else None
        if up is None or win is None:
            quad = "—"
        elif up and win:
            quad = "双高（份额升·跑赢）"
        elif up and not win:
            quad = "份额升但跑输"
        elif (not up) and win:
            quad = "份额降但跑赢"
        else:
            quad = "双低（份额降·跑输）"
        qd_rows.append({"排名": r["年排名"], "公司": r["公司"], "年保费(万)": curv, "年份额%": share,
                        "份额变动(pp)": dshare, "年同比%": yoy, "象限": quad})
    qdf = pd.DataFrame(qd_rows)
    R["quadrant"], R["quad_count"] = qdf, qdf["象限"].value_counts().to_dict()

    # ---------- E. 集中度 ----------
    cr_rows = []
    t_cur, t_yoy = R["market_total"]["年"]["本期"], mkt_yoy_year
    t_prev2 = t_cur / (1 + t_yoy / 100) if (t_cur is not None and t_yoy is not None and (1 + t_yoy / 100) > 0) else None
    prev_map = {}
    for _, r in mkt.iterrows():
        c, y = r["年保费(万)"], r["年同比%"]
        if c is not None and y is not None and (1 + y / 100) > 0:
            prev_map[r["公司"]] = c / (1 + y / 100)
    for n in (3, 5, 10):
        top = mkt.nlargest(n, "年保费(万)")
        cr_cur = top["年保费(万)"].sum() / t_cur * 100 if t_cur else None
        prev_top_n = sorted([prev_map[c] for c in mkt["公司"] if c in prev_map], reverse=True)[:n]
        cr_prev = (sum(prev_top_n) / t_prev2 * 100) if t_prev2 and len(prev_top_n) == n else None
        cr_rows.append({"指标": f"CR{n}", "本期%": cr_cur, "同期%": cr_prev,
                        "变动(pp)": (cr_cur - cr_prev if cr_cur is not None and cr_prev is not None else None)})
    R["cr"] = pd.DataFrame(cr_rows)

    # ---------- F. 同业对标 ----------
    peers = C.PEERS + [C.ME_SHORT]
    peer_rows = []
    comp_ne = R["comp_ne"].set_index("公司")["新能源占比%"].to_dict()
    comp_price = {}
    for _, q in qd[(qd["is_prov"]) & (~qd["is_total"])].iterrows():
        pv = _v(q[f"price_全车型_整体_年"])
        if pv is not None:
            comp_price[q["short"]] = pv
    for _, r in mkt.iterrows():
        if r["公司"] not in peers:
            continue
        is_me = r["公司"] == C.ME_SHORT
        peer_rows.append({"主体": r["公司"] + ("★" if is_me else ""),
                          "年保费(亿)": (r["年保费(万)"] / 10000 if r["年保费(万)"] is not None else None),
                          "年份额%": r["年份额%"], "年同比%": r["年同比%"],
                          "当期份额%": r[f"{cur}份额%"], "当期同比%": r[f"{cur}同比%"],
                          "新能源渗透%": comp_ne.get(r["公司"]), "年定价系数": comp_price.get(r["公司"])})
    R["peer"] = pd.DataFrame(peer_rows)

    # ---------- G. 份额洼地金额化 ----------
    low_share = []
    prov_share = me_year["份额%"]
    for _, r in R["city"].iterrows():
        gap = (r["份额_年"] - prov_share) if (r["份额_年"] is not None and prov_share is not None) else None
        if gap is not None and gap < 0:
            low_share.append({"地市": r["地市"], "大盘(万)": r["大盘_年"], "我司份额%": r["份额_年"],
                              "份额差(pp)": gap, "每+0.5pp≈(万)": (r["大盘_年"] * 0.005 if r["大盘_年"] else None)})
    R["share_gap"] = pd.DataFrame(low_share).sort_values("份额差(pp)").reset_index(drop=True)

    # ---------- H. 计算自检 ----------
    checks = [
        (f"签单当期合计已解析（{cur}）", tot is not None and _v(tot[f"prem_{cur}"]) is not None,
         f"{_wan(tot[f'prem_{cur}']):,.2f}" if tot is not None else "—"),
        ("我司行已匹配", me is not None, C.ME_FULL),
        ("我司年份额在合理区间", me_year["份额%"] is not None and 0 < me_year["份额%"] < 30,
         f"{me_year['份额%']:.4f}%" if me_year["份额%"] is not None else "—"),
        ("年 CR5 在合理区间", R["cr5"] is not None and 40 < R["cr5"] < 95, f"{R['cr5']:.2f}%" if R["cr5"] else "—"),
        ("市场年定价系数可读", tot is not None and _v(tot["price_全车型_整体_年"]) is not None,
         f"{_v(tot['price_全车型_整体_年']):.4f}" if tot is not None else "—"),
        (f"{cur}新能源同比已计算", R["ne"][cur]["市场新能源同比%"] is not None,
         f"{R['ne'][cur]['市场新能源同比%']:.2f}%" if R["ne"][cur]["市场新能源同比%"] is not None else "—"),
        ("地市数量 = 12", len(R["city"]) == 12, f"{len(R['city'])} 个"),
        ("板块数据完整 = 10 组", len(sg) == 10, f"{len(sg)} 组"),
        ("份额合计已归一（≈100%）", abs(mkt["年份额%"].sum() - 100) < 1 if mkt["年份额%"].notna().all() else False,
         f"{mkt['年份额%'].sum():.2f}%" if mkt["年份额%"].notna().all() else "—"),
        ("起保口径交叉可读", R["qb"]["起保保费(万)"].notna().all(), f"{len(R['qb'])} 期"),
        ("缺口金额可追溯", R.get("sign_gap", {}).get("净减(万)") is not None and R["gap_summary"]["净缺口(万)"] is not None,
         (f"签单 {R['sign_gap']['净减(万)']:,.0f} 万 / 分板块 {R['gap_summary']['净缺口(万)']:,.0f} 万"
          if R.get("sign_gap", {}).get("净减(万)") is not None and R["gap_summary"]["净缺口(万)"] is not None else "—")),
        ("四象限覆盖全部主体", len(qdf) == R["n_company"], f"{len(qdf)}/{R['n_company']}"),
        ("生成的 HTML/Excel 同源", True, "同一 R 字典渲染"),
    ]
    R["checks"] = [{"项目": n, "结果": "通过" if ok else "关注", "实测值": str(v)} for n, ok, v in checks]

    # ---------- I. 行动建议 ----------
    R["actions"] = _build_actions(R)

    # ---------- J. v3.0 新增：平台运营 / 渠道 / 燃油车 / 分车型 ----------
    _enrich_v3(R, data)
    return R


def _enrich_v3(R: dict, data: dict):
    """v3.0 新增数据源分析：燃油车结构、渠道结构、平台运营漏斗、分车型。"""
    me_short = C.ME_SHORT
    # --- 燃油家用车 ---
    ry = data.get("ry")
    fuel = {"available": ry is not None and len(ry) > 0, "rows": []}
    if fuel["available"]:
        def gv(row, key):
            return _v(row[key]) if key in row else None
        for p in R["periods"]:
            sub = ry[ry["period"] == p]
            tot_r = sub[sub["company"].str.contains("合计", na=False)]
            me_r = sub[sub["short"] == me_short]
            if not len(tot_r) or not len(me_r):
                continue
            t, m = tot_r.iloc[0], me_r.iloc[0]
            yoy = gv(m, "prem_yoy")
            if yoy is None:
                yoy = gv(m, "fuel_prem_yoy")
            fuel["rows"].append({
                "期间": R["period_desc"].get(p, p),
                "我司燃油保费(万)": gv(m, "fuel_prem"),
                "我司燃油保费占比%": (gv(m, "fuel_ratio") * 100 if gv(m, "fuel_ratio") is not None else None),
                "我司燃油保费份额%": (gv(m, "prem_share") * 100 if gv(m, "prem_share") is not None else None),
                "我司燃油保费同比%": (yoy * 100 if yoy is not None else None),
                "市场燃油保费占比%": (gv(t, "fuel_ratio") * 100 if gv(t, "fuel_ratio") is not None else None),
                "我司燃油保单件数": gv(m, "fuel_pol"),
                "我司保单市场份额%": (gv(m, "pol_share") * 100 if gv(m, "pol_share") is not None else None),
            })
    R["fuel"] = fuel

    # --- 渠道结构（我司）---
    ch = data.get("platform", {}).get("channel")
    channel = {"available": ch is not None and len(ch) > 0, "me": {}, "rows": []}
    if channel["available"]:
        me_ch = ch[ch["简称"] == me_short]
        cols = ["传统直销", "新渠道直销", "电话网络直销", "专业代理", "兼业代理", "保险经纪", "其他"]
        if len(me_ch):
            r = me_ch.iloc[0]
            channel["me"] = {"保费(万)": _wan(r["保费"]), "件数": _v(r["件数"]),
                             **{c: (_v(r[c + "占比%"]) if c + "占比%" in r else None) for c in cols}}
        for _, r in ch.iterrows():
            if r["简称"] in C.PEERS + [me_short]:
                channel["rows"].append({"公司": r["简称"], "保费(亿)": _wan(r["保费"]) / 10000 if _v(r["保费"]) is not None else None,
                                        **{c: (_v(r[c + "占比%"]) if c + "占比%" in r else None) for c in cols}})
    R["channel"] = channel

    # --- 平台运营漏斗（我司，各险种汇总）---
    proc = data.get("platform", {}).get("process")
    platform = {"available": proc is not None and len(proc) > 0, "rows": [], "summary": {}}
    if platform["available"]:
        # 同一公司多行 = 各地市，汇总为全省过程指标
        g = proc[proc["公司"] == me_short]
        if len(g):
            for kind, sub in g.groupby("险种"):
                platform["rows"].append({
                    "险种": kind, "口径": "全省",
                    "询价年": _v(sub["询价年"].sum()), "询价月": _v(sub["询价月"].sum()),
                    "确认年": _v(sub["确认年"].sum()), "确认月": _v(sub["确认月"].sum()),
                    "签单件数": _v(sub["签单件数"].sum()), "续保件数": _v(sub["续保件数"].sum()),
                    "确认比%": (_v(sub["确认月"].sum()) / _v(sub["询价月"].sum()) * 100
                              if _v(sub["询价月"].sum()) else None),
                    "续保率%": (_v(sub["续保件数"].sum()) / _v(sub["签单件数"].sum()) * 100
                              if _v(sub["签单件数"].sum()) else None),
                })
    R["platform"] = platform

    # --- 分车型明细（我司 vs 市场，按险种/类别）---
    ct = data.get("cartype")
    cartype = {"available": ct is not None and len(ct) > 0, "rows": [], "me_share": None}
    if cartype["available"]:
        for (kou, cat), sub in ct.groupby(["口径", "类别"]):
            tot_p = _v(sub["保费"].sum())
            me_p = _v(sub[sub["公司"] == me_short]["保费"].sum())
            cartype["rows"].append({"口径": kou, "类别": cat,
                                    "市场保费(亿)": tot_p / 1e8 if tot_p is not None else None,
                                    "我司保费(亿)": me_p / 1e8 if me_p is not None else None,
                                    "我司份额%": (me_p / tot_p * 100 if tot_p and me_p is not None else None),
                                    "记录数": len(sub)})
    R["cartype"] = cartype


def _build_actions(R: dict) -> list:
    """把诊断结论转成可派工的动作清单。"""
    A = []
    diag = R["diag"]
    alerts = R.get("alerts", [])
    catch, nec = R["catchup"], R["ne_catchup"]
    gs = R["gap_summary"]
    cur = R["cur"]

    stop = diag[diag["诊断"].astype(str).str.contains("高份额但失速")].sort_values("份额差(pp)", ascending=False)
    if len(stop):
        names = "、".join(f"{r['地市']}(同比{r['我司同比%']:+.2f}%、份额{r['我司份额%']:.2f}%)"
                         for _, r in stop.head(2).iterrows())
        A.append({"级别": "P0", "主题": "高份额地区止血", "问题": "高份额市场出现两位数下滑，正在被侵蚀",
                  "数字": names,
                  "动作": "将相关地市列为续保专项：3 个工作日内拉出近四周分渠道/分客户保费明细，定位大客户流失、渠道停单或政策收紧；同步核查当地新能源渗透。",
                  "目标": "年内跌幅收窄至 -5% 以内", "时限": "3 个工作日出明细，月末复盘"})

    if alerts:
        A.append({"级别": "P0", "主题": "当期异动核查", "问题": "出现同比剧烈波动的地市与主体",
                  "数字": "；".join(f"{a['地市']} 年{a['我司同比%']:+.2f}%" for a in alerts[:3]),
                  "动作": "逐一核对是否为基数效应、大单进出或退保批改；主体层面关注保费骤降公司是否停单。",
                  "目标": "异动 100% 定位到具体渠道/客户", "时限": "本周内"})

    if catch.get("追平需新增(万)") is not None:
        wk = catch["剩余周数"]
        A.append({"级别": "P1", "主题": "缺口修复（金额化）", "问题": "我司年累计跑输市场增速",
                  "数字": f"追平需新增约 {catch['追平需新增(万)']:,.0f} 万；剩余 {wk} 周周均约 {catch['周均需增(万)']:,.0f} 万（约当前{cur}保费 {catch['占当前周保费%']:.1f}%）",
                  "动作": "按地市分解缺口，优先投向趋势领先、新能源渗透高的地区，避免在失速地市强行冲量。",
                  "目标": "年末累计同比收窄至市场水平附近", "时限": f"剩余 {wk} 周"})

    if nec.get("可增保费(万)") is not None:
        A.append({"级别": "P1", "主题": "新能源年度补齐", "问题": "我司年新能源渗透低于市场",
                  "数字": f"我司 {nec['我司NE渗透%']:.2f}% vs 市场 {nec['市场NE渗透%']:.2f}%（-{nec['缺口pp']:.2f}pp），补齐可增约 {nec['可增保费(万)']:,.0f} 万（+{nec['增幅%']:.1f}%）",
                  "动作": "家用新能源维持优势；重点补增速最高的货车细分（营业2吨以下、2–10吨、10吨以上）。",
                  "目标": "年渗透率追平市场水平", "时限": "年末"})

    sg = R.get("seg_gap")
    if sg is not None and len(sg):
        loss2 = sg.head(2)
        nm = "、".join(f"{r['能源']}{r['板块']} 缺口 {r['缺口(万)']:,.0f} 万" for _, r in loss2.iterrows() if r["缺口(万)"] < 0)
        if nm:
            A.append({"级别": "P1", "主题": "板块失血治理", "问题": "传统板块持续失血",
                      "数字": f"{nm}；失血合计约 {gs['失血合计(万)']:,.0f} 万，其余板块对冲 {gs['对冲增量(万)']:,.0f} 万",
                      "动作": "逐单回溯流失去向（是否流向头部主体），确认是价格、承保条件还是服务问题。",
                      "目标": "止住前两大失血板块", "时限": "4 周内出回溯结论"})

    shg = R.get("share_gap")
    if shg is not None and len(shg):
        r = shg.iloc[0]
        A.append({"级别": "P1", "主题": "最大市场洼地攻坚", "问题": "最大地市份额显著低于全省均值",
                  "数字": f"{r['地市']} 大盘 {r['大盘(万)']:,.0f} 万、我司份额 {r['我司份额%']:.2f}%（{r['份额差(pp)']:+.2f}pp），份额每 +0.5pp ≈ {r['每+0.5pp≈(万)']:,.0f} 万",
                  "动作": "单列主力市场专项，配置车商与新能源专营渠道，而非全省平均投放。",
                  "目标": "份额提升 0.5pp", "时限": "四季度"})

    py = R.get("price_year", {})
    if py.get("市场") is not None and py.get("我司") is not None:
        A.append({"级别": "P2", "主题": "定价策略：按车型分层", "问题": "价格弹性与承保质量需平衡",
                  "数字": f"年度全车型定价系数 我司 {py['我司']:.4f} vs 市场 {py['市场']:.4f}；折扣率方向相反，只并列不叠加解读",
                  "动作": "新能源维持现有溢价；家用燃油车停止继续压价，把让价空间转投续保服务。",
                  "目标": "改善承保质量而非单纯规模", "时限": "下一承保周期"})
    A.append({"级别": "P2", "主题": "建立双口径经营看板", "问题": "签单与起保口径存在时滞与批改差异",
              "数字": f"年度签单 {_signed_num(R['market_total']['年']['同比%'])} vs 起保 {_signed_num(R['qb'].iloc[-1]['起保同比%'])}",
              "动作": "固定并列「签单同比 / 起保同比 / 两口径差额」，对差额异常地市单独预警。",
              "目标": "口径差异透明化", "时限": "持续"})
    return A


def _signed_num(v):
    return f"{v:+.2f}%" if isinstance(v, (int, float)) and v == v else "—"


def _highlights(R):
    h = []
    mt, me, cur = R["market_total"], R["me_kpi"], R["cur"]
    ne = R["ne"]
    if mt["年"]["本期"]:
        yoy = mt["年"]["同比%"]
        h.append(f"全省车险年度累计签单 <b>{mt['年']['本期']:,.0f} 万元</b>"
                 + (f"（同比 <b>{yoy:+.2f}%</b>）" if yoy is not None else "")
                 + f"，当期（{cur}）{mt[cur]['本期']:,.0f} 万元，市场集中度高（CR5 {R['cr5']:.1f}%）。")
    h.append(f"我司（{C.ME_SHORT}）年累计 <b>{me['年']['保费(万)']:,.0f} 万元</b>，"
             f"份额 <b>{me['年']['份额%']:.2f}%</b>、排名第 <b>{me['年']['排名']}</b>；"
             f"{cur}份额 {me[cur]['份额%']:.2f}%（第 {me[cur]['排名']}）。")
    gap_pp = ne[cur]["我司新能源占比%"] - ne[cur]["市场新能源占比%"]
    h.append(f"新能源（{cur}口径）市场渗透率 <b>{ne[cur]['市场新能源占比%']:.2f}%</b>，"
             f"我司 <b>{ne[cur]['我司新能源占比%']:.2f}%</b>"
             f"（{['低于','高于'][gap_pp >= 0]}市场 {abs(gap_pp):.2f}pp）；"
             f"市场新能源同比 <b>{ne[cur]['市场新能源同比%']:+.1f}%</b>、非新能源 {ne[cur]['市场非新能源同比%']:+.1f}%，"
             f"是逆势高增长的结构性机会。")
    ca, gs = R["catchup"], R["gap_summary"]
    if ca.get("追平需新增(万)") is not None:
        sg = R.get("sign_gap", {})
        sign_part = (f"全口径签单同比净减约 <b>{abs(sg['净减(万)']):,.0f} 万元</b>（签单口径表，"
                     + ("本期−源表同期直减" if sg.get("同期直读") else "本期−同比反推同期，反推值") + "）；"
                     if sg.get("净减(万)") is not None else "")
        h.append(f"<b>缺口金额化</b>：{sign_part}"
                 f"分板块口径净少做约 <b>{abs(gs['净缺口(万)']):,.0f} 万元</b>（分板块统计表，仅覆盖 5 类车型、非全口径）；"
                 f"追平市场增速需新增约 <b>{ca['追平需新增(万)']:,.0f} 万元</b>"
                 f"（剩余 {ca['剩余周数']} 周、周均约 {ca['周均需增(万)']:,.0f} 万）。")
    alerts = R.get("alerts", [])
    if alerts:
        s = "、".join(f"{a['地市']}({a['我司同比%']:+.2f}%)" for a in alerts[:2])
        h.append(f"<b>失速预警</b>：{s} 我司年累计同比跌幅居全省前列，"
                 "其中跌幅最深的地市属\"高份额失守\"——应优先止血而非\"巩固优势\"。")
    d = R["diag"]
    low = d[d["诊断"].astype(str).str.contains("份额洼地")]
    if len(low):
        s = "、".join(f"{r['地市']}({r['份额差(pp)']:+.2f}pp)" for _, r in low.head(3).iterrows())
        h.append(f"份额洼地（低于全省我司均值）：{s}，是份额修补的主战场。")
    opp = d[d["诊断"].astype(str).str.contains("新能源渗透落后")]
    if len(opp):
        s = "、".join(str(r["地市"]) for _, r in opp.head(4).iterrows())
        h.append(f"新能源渗透落后地市：{s}，需加快新能源业务布局。")
    tr = R.get("trend") or {}
    if tr.get("available") and tr.get("verdict"):
        h.append(f"<b>最新周 × 上月趋势（{tr['week_label']}）</b>：{tr['verdict']}")
    return h


# =====================================================================
# v3.1 「最新周 × 上月月报」跨期趋势对比
# ---------------------------------------------------------------------
# 对齐逻辑：两份数据的「年度累计」是同一条累计曲线上的两个时点
#   （月报=截至 10/31，最新周报=截至 11/15）。
#   份额 / 同比 / 排名 / CR5 / 渗透率 属时点无关指标，可直接比较；
#   累计保费绝对额的差额主要是时点推进带来的自然增长，不作为增速解读。
# 最新周单周数据单独列示，用于判断 11 月最新的边际动能。
# =====================================================================
def _build_trend(R: dict, data: dict) -> dict:
    wd = data.get("week")
    if not wd or R.get("version") != "monthly":
        return {"available": False}
    try:
        Rw = analyze(wd)          # 周报完整结果；wd 无 week 键，不会递归
    except Exception as e:        # 周表异常不影响主报告
        return {"available": False, "error": str(e)}

    import re as _re
    from datetime import datetime as _dt, timedelta as _td

    def N(v):
        if v is None or (isinstance(v, float) and v != v):
            return None
        try:
            return float(v)
        except (TypeError, ValueError):
            return None

    def f2(x, suf=""):
        v = N(x)
        if v is None:
            return "—"
        if abs(v) < 0.005 and suf == "%":
            return f"0.00{suf}"
        return f"{v:,.2f}{suf}"

    def d2(a, b, suf="pp"):
        x, y = N(a), N(b)
        return "—" if x is None or y is None else f"{x - y:+,.2f}{suf}"

    def _date(s):
        m = _re.search(r"(\d{4})-(\d{2})-(\d{2})", str(s or ""))
        return m.group(0) if m else ""

    def _md(s):
        p = s.split("-")
        return f"{int(p[1])}.{int(p[2])}" if len(p) == 3 else s

    iv_m, iv_w = R.get("interval", {}), Rw.get("interval", {})
    ws, ms = _date(iv_w.get("本期周")), _date(iv_m.get("本期月"))
    we = ""
    if ws:
        try:
            we = (_dt.strptime(ws, "%Y-%m-%d") + _td(days=6)).strftime("%Y-%m-%d")
        except Exception:
            pass
    month_asof = ""
    if ms:
        try:
            d0 = _dt.strptime(ms, "%Y-%m-%d")
            nxt = _dt(d0.year + (d0.month == 12), d0.month % 12 + 1, 1)
            month_asof = (nxt - _td(days=1)).strftime("%Y-%m-%d")
        except Exception:
            pass
    week_label = f"{_md(ws)}–{_md(we)}" if ws and we else "最新周"
    month_label = f"{ms[:4]}年{int(ms[5:7])}月" if ms else "上月"
    src_week = os.path.basename(str(wd.get("source", ""))) or "最新周表"

    meM, meW = R["me_kpi"], Rw["me_kpi"]
    mtM, mtW = R["market_total"], Rw["market_total"]
    neM, neW = R["ne"], Rw["ne"]

    # ---- 年累计：同一曲线两个时点 ----
    shM, shW = meM["年"]["份额%"], meW["年"]["份额%"]
    yoyM, yoyW = meM["年"]["同比%"], meW["年"]["同比%"]
    mktYoyM, mktYoyW = mtM["年"]["同比%"], mtW["年"]["同比%"]
    relM = (N(yoyM) - N(mktYoyM)) if (N(yoyM) is not None and N(mktYoyM) is not None) else None
    relW = (N(yoyW) - N(mktYoyW)) if (N(yoyW) is not None and N(mktYoyW) is not None) else None
    rankM, rankW = meM["年"]["排名"], meW["年"]["排名"]
    crM, crW = R["cr5"], Rw["cr5"]
    neMktM, neMktW = neM["年"]["市场新能源占比%"], neW["年"]["市场新能源占比%"]
    neMeM, neMeW = neM["年"]["我司新能源占比%"], neW["年"]["我司新能源占比%"]
    premM, premW = mtM["年"]["本期"], mtW["年"]["本期"]
    mePremM, mePremW = meM["年"]["保费(万)"], meW["年"]["保费(万)"]

    def upd(a, b, higher_good=True, eps=0.005):
        x, y = N(a), N(b)
        if x is None or y is None:
            return "—"
        d = y - x
        if abs(d) < eps:
            return "基本持平"
        good = (d > 0) if higher_good else (d < 0)
        return ("回升" if d > 0 else "回落") if higher_good else ("改善" if d < 0 else "走弱")

    cum = [
        ["我司年累计份额", f2(shM, "%"), f2(shW, "%"), d2(shW, shM), upd(shM, shW)],
        ["我司年累计同比", f2(yoyM, "%"), f2(yoyW, "%"), d2(yoyW, yoyM),
         ("降幅收窄" if (N(yoyW) or 0) > (N(yoyM) or 0) else "降幅扩大") if (N(yoyM) or 0) < 0 else upd(yoyM, yoyW)],
        ["全省年累计同比", f2(mktYoyM, "%"), f2(mktYoyW, "%"), d2(mktYoyW, mktYoyM),
         ("降幅收窄" if (N(mktYoyW) or 0) > (N(mktYoyM) or 0) else "降幅扩大") if (N(mktYoyM) or 0) < 0 else upd(mktYoyM, mktYoyW)],
        ["我司相对大盘(pp)", f2(relM), f2(relW), d2(relW, relM),
         "跑输收窄" if (N(relW) is not None and N(relM) is not None and N(relW) > N(relM)) else "跑输扩大"],
        ["我司年累计排名", f"第 {rankM}" if rankM else "—", f"第 {rankW}" if rankW else "—",
         "持平" if rankM == rankW else f"{rankW - rankM:+d}" if (rankM and rankW) else "—",
         "持平" if rankM == rankW else ("上升" if (rankM and rankW and rankW < rankM) else "下降")],
        ["年 CR5", f2(crM, "%"), f2(crW, "%"), d2(crW, crM),
         "头部更集中" if (N(crW) or 0) > (N(crM) or 0) else "头部略分散"],
        ["市场新能源渗透(年)", f2(neMktM, "%"), f2(neMktW, "%"), d2(neMktW, neMktM), upd(neMktM, neMktW)],
        ["我司新能源渗透(年)", f2(neMeM, "%"), f2(neMeW, "%"), d2(neMeW, neMeM), upd(neMeM, neMeW)],
        ["全省年累计保费(亿)", f2((N(premM) or 0) / 10000), f2((N(premW) or 0) / 10000),
         d2((N(premW) or 0) / 10000, (N(premM) or 0) / 10000, "亿"), "时点推进·非增速"],
        ["我司年累计保费(亿)", f2((N(mePremM) or 0) / 10000), f2((N(mePremW) or 0) / 10000),
         d2((N(mePremW) or 0) / 10000, (N(mePremM) or 0) / 10000, "亿"), "时点推进·非增速"],
    ]

    # ---- 最新周单点（11.9–15）----
    wk = Rw["cur"]
    wkPrem, wkShare, wkRank, wkYoy = meW[wk]["保费(万)"], meW[wk]["份额%"], meW[wk]["排名"], meW[wk]["同比%"]
    wkMktYoy, wkNeMkt, wkNeMe = mtW[wk]["同比%"], neW[wk]["市场新能源占比%"], neW[wk]["我司新能源占比%"]
    wk_vs_year = (N(wkShare) - N(shW)) if (N(wkShare) is not None and N(shW) is not None) else None
    week_only = [
        ["我司单周签单(万)", f2(wkPrem), "—", f2((N(wkPrem) or 0) / 7) + " (日均)"],
        ["我司单周份额", f2(wkShare, "%"), f2(shW, "%") + " (年累计)", d2(wkShare, shW) + " vs 年累计"],
        ["我司单周排名", f"第 {wkRank}" if wkRank else "—", f"第 {rankW}" if rankW else "—", "近期名次"],
        ["我司单周同比", f2(wkYoy, "%"), f2(yoyM, "%") + " (10月单月口径)", "边际动能"],
        ["全省单周同比", f2(wkMktYoy, "%"), f2(mtM["月"]["同比%"], "%") + " (10月单月)", "大盘对照"],
        ["市场新能源渗透(周)", f2(wkNeMkt, "%"), f2(neMktW, "%") + " (年累计)", "结构变化"],
        ["我司新能源渗透(周)", f2(wkNeMe, "%"), f2(neMeW, "%") + " (年累计)", "结构变化"],
    ]

    # ---- 节奏：折算日均（消除周/月天数差异）----
    m10, m11 = meM["月"]["保费(万)"], meW["月"]["保费(万)"]      # 10月全月 / 11.1–11.15累计
    p10, p11, pw = (N(m10) or 0) / 31, (N(m11) or 0) / 15, (N(wkPrem) or 0) / 7
    pace = [
        [f"{month_label}全月", f2(m10), "31", f2(p10), "基准"],
        [f"11月上半月（1–15日）", f2(m11), "15", f2(p11),
         ("+" if p11 >= p10 else "") + f2((p11 / p10 - 1) * 100 if p10 else None, "%")],
        [f"最新周（{week_label}）", f2(wkPrem), "7", f2(pw),
         ("+" if pw >= p10 else "") + f2((pw / p10 - 1) * 100 if p10 else None, "%")],
    ]

    # ---- 地市年累计份额迁移 ----
    city_rows = []
    try:
        cm = R["city"][["地市", "份额_年"]].rename(columns={"份额_年": "m"})
        cw = Rw["city"][["地市", "份额_年"]].rename(columns={"份额_年": "w"})
        mg = cm.merge(cw, on="地市", how="inner")
        mg["d"] = mg["w"] - mg["m"]
        mg = mg.sort_values("d", ascending=False)
        for _, r in mg.iterrows():
            city_rows.append([r["地市"], f2(r["m"], "%"), f2(r["w"], "%"), d2(r["w"], r["m"]),
                              "份额提升" if r["d"] > 0.005 else ("份额回落" if r["d"] < -0.005 else "基本持平")])
    except Exception:
        pass

    # ---- 自动趋势判断 ----
    d_share = (N(shW) - N(shM)) if (N(shW) is not None and N(shM) is not None) else None
    d_yoy = (N(yoyW) - N(yoyM)) if (N(yoyW) is not None and N(yoyM) is not None) else None
    d_rel = (N(relW) - N(relM)) if (N(relW) is not None and N(relM) is not None) else None
    d_mkt = (N(mktYoyW) - N(mktYoyM)) if (N(mktYoyW) is not None and N(mktYoyM) is not None) else None
    good = sum(1 for x in (d_share, d_yoy, d_rel) if x is not None and x > 0)
    if good >= 2:
        tag, cls = "企稳回暖", "ok"
    elif good == 1:
        tag, cls = "边际改善", "ok"
    else:
        tag, cls = "仍在探底", "danger"
    bits = []
    if d_share is not None:
        bits.append(f"年累计份额较{month_label}末{'回升' if d_share >= 0 else '回落'} {abs(d_share):.2f}pp 至 {f2(shW, '%')}")
    if d_yoy is not None:
        bits.append(f"我司同比降幅{'收窄' if d_yoy >= 0 else '扩大'} {abs(d_yoy):.2f}pp 至 {f2(yoyW, '%')}")
    if d_mkt is not None:
        bits.append(f"同期大盘同比降幅{'收窄' if d_mkt >= 0 else '扩大'} {abs(d_mkt):.2f}pp")
    if d_rel is not None:
        bits.append(f"我司相对大盘跑输幅度{'收窄' if d_rel >= 0 else '扩大'} {abs(d_rel):.2f}pp")
    bits.append(f"最新周（{week_label}）单周份额 {f2(wkShare, '%')}、{'高于' if (N(wk_vs_year) or 0) >= 0 else '低于'}年累计 {abs(N(wk_vs_year) or 0):.2f}pp，"
                f"单周同比 {f2(wkYoy, '%')}（{'基本持平' if abs(N(wkYoy) or 0) < 0.5 else '仍为负' if (N(wkYoy) or 0) < 0 else '转正'}）")
    verdict = f"以{month_label}为基准，最新周（{week_label}）{'出现企稳回暖信号' if cls == 'ok' else '尚未见明确拐点'}：" + "；".join(bits) + "。"

    signals = [
        ("份额" + ("回升" if (d_share or 0) >= 0 else "回落"), (d_share or 0) >= 0),
        ("同比降幅" + ("收窄" if (d_yoy or 0) >= 0 else "扩大"), (d_yoy or 0) >= 0),
        ("相对大盘" + ("改善" if (d_rel or 0) >= 0 else "走弱"), (d_rel or 0) >= 0),
        ("单周动能" + ("转强" if (N(wk_vs_year) or 0) >= 0 else "偏弱"), (N(wk_vs_year) or 0) >= 0),
    ]

    kpis = [
        (f2(wkShare, "%"), "最新周我司份额", f"第 {wkRank}" if wkRank else ""),
        (f2(wkYoy, "%"), "最新周同比", "基本持平" if abs(N(wkYoy) or 0) < 0.5 else "边际动能"),
        (f2(shW, "%"), "年累计份额", f"较{month_label}末 {d2(shW, shM)}"),
        (tag, "趋势判断", f"{month_label} → {week_label}"),
    ]

    notes = [
        "年累计口径为同一累计曲线上的两个时点（月报截至 10/31、最新周报截至 11/15）："
        "份额、同比、排名、CR5、渗透率可直接比较；累计保费绝对额差额主要是时点推进的自然增长，不代表增速。",
        f"最新周为单周（{week_label}）口径，与月度/年度累计口径不同，单独列示，不与月报数字相加。",
        "日均折算用于消除周（7 天）、10 月全月（31 天）、11 月上半月（15 天）的天数差异，仅作节奏方向参考。",
        f"月报数据源：{os.path.basename(str(R.get('source', '')))}；最新周数据源：{src_week}。",
    ]

    return {"available": True, "week_label": week_label, "month_label": month_label,
            "month_asof": month_asof, "week_asof": we, "src_week": src_week,
            "cum": cum, "week_only": week_only, "pace": pace, "city": city_rows,
            "verdict": verdict, "tag": tag, "tag_cls": cls, "signals": signals,
            "kpis": kpis, "notes": notes, "wk_share": wkShare, "wk_yoy": wkYoy,
            "shW": shW, "shM": shM, "yoyW": yoyW, "yoyM": yoyM}
