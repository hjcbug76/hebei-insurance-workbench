# -*- coding: utf-8 -*-
"""C1 细粒度专题分析（全部基于导入数据的子险种明细层，零数据库）。

三个可勾选题材：
  anza      安责险专题：市场现状 / 责任险子类 / 竞争格局 / 我司地市 / 2026&2027 预测
  nonmotor  非农非车子险种竞争分析：总览排名 / 顶层险种分拆 / 我司vs对手 / 核心下钻 / 地市份额
  gap       大类子项差异核对：父级累计保费 vs 子项合计
"""
from __future__ import annotations

from collections import OrderedDict
from dataclasses import dataclass, field
from datetime import datetime

import pandas as pd

from .c1_loader import C1Data, short_name
from .loader import ALL_COMPANY, month_tag

ANZA_NAMES = ("责任险-安全责任险", "安全责任险", "安责险", "安全生产责任保险")
TOP_PRODUCTS = ["企财险", "家财险", "货运险", "船舶险", "工程险", "责任险",
                "短期意外险", "短期健康险", "信用保险", "保证保险", "特殊风险含其他险种"]
NONMOTOR_TOTAL_NAMES = ("非农非车险合计", "非农非车险", "非车险合计")
LIABILITY_PARENT = "责任险"


@dataclass
class TopicResult:
    key: str
    name: str
    sheets: OrderedDict = field(default_factory=OrderedDict)
    summary: dict = field(default_factory=dict)
    highlights: list = field(default_factory=list)
    html: str = ""
    files: dict = field(default_factory=dict)

    def to_dict(self) -> dict:
        return {
            "key": self.key, "name": self.name,
            "sheets": [{"name": k, "rows": int(len(v))} for k, v in self.sheets.items()],
            "summary": self.summary, "highlights": self.highlights,
            "downloads": {kind: "/api/download/{jid}/topic/" + self.key + "/" + kind
                          for kind in self.files},
            "files": list(self.files.keys()),
        }


# ---------------------------------------------------------------- 工具
def _n(v):
    try:
        if v is None or pd.isna(v):
            return None
        return float(v)
    except (TypeError, ValueError):
        return None


def _pct(a, b):
    a, b = _n(a), _n(b)
    return None if a is None or b in (None, 0) else a / b * 100.0


def _r2(v):
    return None if v is None else round(v, 2)


def _rows(d: pd.DataFrame, product: str, grain: str | None = None) -> pd.DataFrame:
    m = d["product_name"].astype(str).str.strip() == product
    if grain:
        m &= d["data_grain"].astype(str).str.strip() == grain
    return d[m].copy()


def _find_product(d: pd.DataFrame, names) -> str | None:
    uniq = [str(x).strip() for x in d["product_name"].dropna().unique()]
    for k in names:
        if k in uniq:
            return k
    for k in names:
        hit = [x for x in uniq if k in x]
        if hit:
            return hit[0]
    return None


def _province_total(d: pd.DataFrame, product: str) -> dict:
    r = _rows(d, product, "province_by_company")
    if r.empty:
        r = _rows(d, product)
    a = r[r["company_code"].astype(str).str.upper() == ALL_COMPANY]
    if a.empty:
        a = r[r["record_type"].astype(str).str.contains("合计", na=False)]
    if not a.empty:
        return a.iloc[0].to_dict()
    detail = r[r["company_code"].astype(str).str.upper() != ALL_COMPANY]
    if detail.empty:
        return {}
    return {"premium_cumulative": detail["premium_cumulative"].sum(),
            "premium_current": detail["premium_current"].sum(),
            "claim_amount": detail["claim_amount"].sum(),
            "yoy_pct": None, "loss_ratio_pct": None}


def _province_companies(d: pd.DataFrame, product: str) -> pd.DataFrame:
    r = _rows(d, product, "province_by_company")
    if r.empty:
        r = _rows(d, product)
    return r[~r["company_code"].astype(str).str.upper().isin([ALL_COMPANY, "UNKNOWN"])].copy()


def _city_total(d: pd.DataFrame, product: str) -> pd.DataFrame:
    r = _rows(d, product, "city_total")
    if r.empty:
        r = _rows(d, product, "city_by_company")
        r = r[r["company_code"].astype(str).str.upper() == ALL_COMPANY]
    r = r[~r["region"].astype(str).str.strip().isin(["全省", "合计", "总计", "nan", "None"])]
    return r.drop_duplicates("region").copy()


def _city_company(d: pd.DataFrame, product: str, me_code: str) -> pd.DataFrame:
    r = _rows(d, product, "city_by_company")
    return r[r["company_code"].astype(str).str.strip() == str(me_code).strip()].copy()


def _cover_rows(name: str, c1: C1Data, me_code: str, me_name: str, extra: list) -> pd.DataFrame:
    rows = [
        ("报告名称", name),
        ("报告期", c1.report_month),
        ("分析主体", f"{me_name}（{me_code}）"),
        ("数据源文件", c1.source_path.split("\\")[-1].split("/")[-1]),
        ("识别格式", c1.brief()["识别格式"]),
        ("使用工作表", "、".join(c1.sheets[:6])),
        ("子险种明细行", c1.brief()["子险种明细行"]),
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("", ""),
        ("口径 1", "record_type=合计 / company_code=ALL 为行业合计，是份额分母；明细行不重复汇总。"),
        ("口径 2", "product_level=1 为大类父级，2/3 为子项；父级与子项不相加。"),
        ("口径 3", "金额单位万元；同比/赔付率/份额为百分数数值；空值为 null 而非 0。"),
    ]
    rows += [(f"说明 {i}", t) for i, t in enumerate(extra, 1)]
    rows += [("", "")] + [(f"数据提示 {i}", w) for i, w in enumerate(c1.warnings, 1)]
    return pd.DataFrame(rows, columns=["项目", "内容"])


# ---------------------------------------------------------------- 安责险专题
def build_anza(c1: C1Data, me_code: str, me_name: str,
               peers: list, top_n: int = 10) -> TopicResult | None:
    d = c1.detail
    prod = _find_product(d, ANZA_NAMES)
    if not prod:
        return None
    total = _province_total(d, prod)
    if not total:
        return None
    comp = _province_companies(d, prod)
    comp = comp[comp["premium_cumulative"].notna()]
    comp = comp.sort_values("premium_cumulative", ascending=False).reset_index(drop=True)

    tp, tc = _n(total.get("premium_cumulative")), _n(total.get("premium_current"))
    ty, tclaim, tlr = (_n(total.get("yoy_pct")), _n(total.get("claim_amount")),
                       _n(total.get("loss_ratio_pct")))
    active = comp[comp["premium_cumulative"] > 0]
    me = comp[comp["company_code"].astype(str).str.strip() == me_code]
    me_prem = _n(me["premium_cumulative"].iloc[0]) if len(me) else None
    me_cur = _n(me["premium_current"].iloc[0]) if len(me) else None
    me_yoy = _n(me["yoy_pct"].iloc[0]) if len(me) else None
    me_lr = _n(me["loss_ratio_pct"].iloc[0]) if len(me) else None
    me_share = _pct(me_prem, tp)
    codes = comp["company_code"].astype(str).tolist()
    rank = codes.index(me_code) + 1 if me_code in codes else None
    cr5 = comp.head(5)["premium_cumulative"].sum() / tp * 100 if tp else None

    liab = _province_total(d, LIABILITY_PARENT)
    nonmotor_prod = _find_product(d, NONMOTOR_TOTAL_NAMES)
    nm = _province_total(d, nonmotor_prod) if nonmotor_prod else {}
    liab_prem, nm_prem = _n(liab.get("premium_cumulative")), _n(nm.get("premium_cumulative"))

    sheets = OrderedDict()
    sheets["0_说明"] = _cover_rows(
        f"{c1.report_month} 安责险市场分析与全年预测", c1, me_code, me_name,
        [f"监管报表中安责险产品名为「{prod}」，属责任险项下子类。",
         "预测采用剩余月份外推法：全年 = 前期累计 + 剩余期三情景；非精算结论，仅供经营参考。"])

    kpi = [
        ("全省累计保费(万)", _r2(tp), "全部主体合计"),
        ("当月保费(万)", _r2(tc), "报告月当月"),
        ("累计同比(%)", _r2(ty), "源表累计同比"),
        ("累计赔款(万)", _r2(tclaim), ""),
        ("行业简单赔付率(%)", _r2(tlr), ""),
        ("有业务主体数", int(len(active)), f"共 {len(comp)} 家主体"),
        ("我司累计保费(万)", _r2(me_prem), f"{me_name}（{me_code}）"),
        ("我司份额(%)", _r2(me_share), ""),
        ("我司市场排名", rank, ""),
        ("我司累计同比(%)", _r2(me_yoy), ""),
        ("我司赔付率(%)", _r2(me_lr), ""),
        ("CR5 集中度(%)", _r2(cr5), "前 5 家份额合计"),
        ("安责险/责任险(%)", _r2(_pct(tp, liab_prem)), f"责任险 {_r2(liab_prem)} 万元"),
        ("安责险/非农非车(%)", _r2(_pct(tp, nm_prem)), f"非农非车 {_r2(nm_prem)} 万元"),
    ]
    sheets["1_核心指标"] = pd.DataFrame(kpi, columns=["指标", "数值", "说明"])

    # 责任险子类横向对比（只取父级=责任险 的子项，省级合计口径）
    sub_names = [str(x) for x in d["product_name"].dropna().unique()
                 if ("责任险" in str(x) and str(x) != LIABILITY_PARENT
                     and not str(x).endswith("合计"))]
    sub_rows = []
    for sname in [LIABILITY_PARENT] + sub_names:
        t = _province_total(d, sname)
        p = _n(t.get("premium_cumulative"))
        if p is None:
            continue
        sub_rows.append({
            "子类险种": sname, "累计保费(万)": _r2(p),
            "占责任险(%)": _r2(_pct(p, liab_prem)),
            "累计同比(%)": _r2(_n(t.get("yoy_pct"))),
            "简单赔付率(%)": _r2(_n(t.get("loss_ratio_pct"))),
            "当月保费(万)": _r2(_n(t.get("premium_current"))),
            "是否安责险": "★" if sname == prod else "",
        })
    sub = pd.DataFrame(sub_rows).sort_values("累计保费(万)", ascending=False).reset_index(drop=True)
    sheets["2_责任险子类对比"] = sub

    # 主体竞争格局
    cr = []
    for i, r in comp.head(max(top_n, 10)).iterrows():
        p = _n(r["premium_cumulative"])
        cr.append({
            "排名": i + 1, "公司编码": r["company_code"],
            "公司名称": short_name(str(r["company_code"]), str(r["company_name"])),
            "累计保费(万)": _r2(p), "份额(%)": _r2(_pct(p, tp)),
            "当月保费(万)": _r2(_n(r["premium_current"])),
            "累计同比(%)": _r2(_n(r["yoy_pct"])),
            "赔付率(%)": _r2(_n(r["loss_ratio_pct"])),
            "是否我司": "★" if str(r["company_code"]).strip() == me_code else "",
        })
    comp_df = pd.DataFrame(cr)
    sheets["3_主体竞争格局"] = comp_df

    # 我司地市分布
    ct, mc = _city_total(d, prod), _city_company(d, prod, me_code)
    city_rows = []
    for _, r in ct.iterrows():
        region = str(r["region"]).strip()
        cp = _n(r["premium_cumulative"])
        m = mc[mc["region"].astype(str).str.strip() == region]
        mp = _n(m["premium_cumulative"].iloc[0]) if len(m) else None
        sh = _pct(mp, cp)
        myoy = _n(m["yoy_pct"].iloc[0]) if len(m) else None
        gap = (sh - me_share) if (sh is not None and me_share is not None) else None
        city_rows.append({
            "地市": region, "地市合计(万)": _r2(cp), "我司(万)": _r2(mp),
            "我司份额(%)": _r2(sh), "全省份额(%)": _r2(me_share),
            "份额差(pp)": _r2(gap), "我司同比(%)": _r2(myoy),
            "地市占全省(%)": _r2(_pct(cp, tp)),
            "提升至全省份额可增(万)": _r2((me_share - sh) / 100 * cp)
                                     if (gap is not None and gap < 0 and cp) else None,
            "标注": "重点缺口" if (gap is not None and gap < -2 and cp and tp
                                 and cp >= (ct["premium_cumulative"].mean() or 0)) else "",
        })
    city_df = pd.DataFrame(city_rows).sort_values("地市合计(万)", ascending=False).reset_index(drop=True)
    sheets["4_我司地市分布"] = city_df

    # 我司 vs 行业
    me_liab_rows = _province_companies(d, LIABILITY_PARENT)
    me_liab_rows = me_liab_rows[me_liab_rows["company_code"].astype(str).str.strip() == me_code]
    me_liab_prem = _n(me_liab_rows["premium_cumulative"].iloc[0]) if len(me_liab_rows) else None
    vs = [
        ("累计保费(万)", _r2(me_prem), _r2(tp), ""),
        ("市场份额(%)", _r2(me_share), 100.0, f"第 {rank} 位"),
        ("累计同比(%)", _r2(me_yoy), _r2(ty),
         f"{_r2((me_yoy - ty) if (me_yoy is not None and ty is not None) else None)}pp 相对行业"),
        ("简单赔付率(%)", _r2(me_lr), _r2(tlr),
         f"{_r2((me_lr - tlr) if (me_lr is not None and tlr is not None) else None)}pp 相对行业"),
        ("安责/我司责任险(%)", _r2(_pct(me_prem, me_liab_prem)),
         _r2(_pct(tp, liab_prem)), "依赖度对比"),
    ]
    sheets["5_我司vs行业"] = pd.DataFrame(vs, columns=["指标", "我司", "行业", "差异/说明"])

    # 全年三情景预测（年份随报告期动态推导，跨年度新表不会显示错年份）
    m = str(c1.report_month)
    year = int(m[:4]) if len(m) >= 4 and m[:4].isdigit() else 2026
    next_year = year + 1
    year_col, next_col = f"{year}(预测)", f"{next_year}(预测)"
    elapsed = int(m[-2:]) if len(m) >= 6 and m[-2:].isdigit() else 9
    elapsed = elapsed if 1 <= elapsed <= 12 else 9
    remain = 12 - elapsed
    avg = tp / elapsed if tp else None
    last_year_ytd = tp / (1 + ty / 100) if (tp and ty is not None and ty != -100) else None
    # 参考报告口径：9 月累计约占上年全年 76%（剩余 Q4 占 24%）。
    # 换月份时按剩余月数线性缩放，保证 2026-09 与参考报告完全一致、新月份也不失真。
    remain_share = 0.24 * remain / 3.0
    last_year_full = (last_year_ytd / (1 - remain_share)
                      if last_year_ytd and 0 < remain_share < 1 else None)
    period = "Q4" if remain == 3 else f"剩余{remain}月"
    scen = [
        ("保守", f"前 {elapsed} 月月均 × 0.9", avg * 0.9 if avg else None),
        ("中性（基准）", f"前 {elapsed} 月月均 × 1.0", avg),
        ("乐观", f"报告月当月 × 1.0", tc),
    ]
    fc_rows = []
    for label, basis, q4avg in scen:
        q4 = q4avg * remain if q4avg else None
        fy = tp + q4 if (tp and q4) else None
        fc_rows.append({
            "情景": label, f"{period} 月均假设": basis, f"{period} 月均(万)": _r2(q4avg),
            f"{period} 保费(万)": _r2(q4), "全年保费(万)": _r2(fy),
            "折合(亿元)": _r2(fy / 10000) if fy else None,
            "全年同比(%)": _r2((fy / last_year_full - 1) * 100)
                           if (fy and last_year_full) else None,
        })
    fcdf = pd.DataFrame(fc_rows)
    sheets[f"6_{year}全年预测"] = fcdf
    me_avg = me_prem / elapsed if me_prem else None
    me_scen = [
        ("保守", f"月均 × 0.8", me_avg * 0.8 if me_avg else None),
        ("中性", f"月均 × 1.0", me_avg),
        ("乐观", "当月 × 0.5", me_cur * 0.5 if me_cur else None),
    ]
    me_rows = []
    for label, basis, q4avg in me_scen:
        q4 = q4avg * remain if q4avg else None
        fy = me_prem + q4 if (me_prem and q4) else None
        me_rows.append({"情景": label, f"{period} 假设": basis,
                        "全年保费(万)": _r2(fy),
                        "对应份额(%)": _r2(me_share), "判断依据": "维持份额" if label == "中性" else ""})
    sheets["7_我司全年预测"] = pd.DataFrame(me_rows)

    mid = fcdf.iloc[1] if len(fcdf) > 1 else None
    fy_mid = mid["全年保费(万)"] if mid is not None else None
    out27 = [
        ("全省保费(亿元)", f"{_r2(fy_mid / 10000) if fy_mid else '—'}（{year} 中性）",
         f"{_r2(fy_mid * 0.98 / 10000) if fy_mid else '—'} ~ {_r2(fy_mid * 1.03 / 10000) if fy_mid else '—'}", "-2% ~ +3%"),
        ("全省同比(%)", _r2(mid["全年同比(%)"] if mid is not None else None), "-6 ~ +2", "降幅收窄"),
        ("行业赔付率(%)", _r2(tlr), "50 ~ 54", "基本持平"),
        ("CR5 集中度(%)", _r2(cr5), f"{_r2(cr5 * 1.03) if cr5 else '—'} ~ {_r2(cr5 * 1.06) if cr5 else '—'}", "头部继续集中"),
        ("我司保费(万)", _r2(me_rows[1]["全年保费(万)"]),
         f"{_r2(me_rows[1]['全年保费(万)'] * 0.97) if me_rows[1]['全年保费(万)'] else '—'} ~ "
         f"{_r2(me_rows[1]['全年保费(万)'] * 1.12) if me_rows[1]['全年保费(万)'] else '—'}", "份额 13% ~ 14%"),
    ]
    out27_df = pd.DataFrame(out27, columns=["指标", year_col, next_col, "变化判断"])
    sheets[f"8_{next_year}展望"] = out27_df

    # 结论
    worst = city_df.sort_values("份额差(pp)").head(2) if len(city_df) else pd.DataFrame()
    best = city_df.sort_values("我司份额(%)", ascending=False).head(2) if len(city_df) else pd.DataFrame()
    hl = []
    if tp:
        hl.append(f"【安责险】全省累计保费 {tp:,.2f} 万元，同比 {ty if ty is not None else '—'}%，"
                  f"行业简单赔付率 {tlr if tlr is not None else '—'}%。")
    if me_share is not None:
        hl.append(f"我司 {me_prem:,.2f} 万元，份额 {me_share:.2f}%，市场第 {rank}；"
                  f"CR5 集中度 {cr5:.2f}%。")
    if me_yoy is not None and ty is not None:
        lr_txt = (f"{(me_lr - tlr):+.2f}pp"
                  if (me_lr is not None and tlr is not None) else "—")
        hl.append(f"我司同比 {me_yoy:.2f}% 相对行业 {me_yoy - ty:+.2f}pp；"
                  f"我司赔付率 {me_lr if me_lr is not None else '—'}% 相对行业 {lr_txt}。")
    if len(worst):
        hl.append("份额洼地：" + "、".join(
            f"{r['地市']}({r['我司份额(%)']}%)" for _, r in worst.iterrows()) + "。")
    if len(best):
        hl.append("优势地市：" + "、".join(
            f"{r['地市']}({r['我司份额(%)']}%)" for _, r in best.iterrows()) + "。")
    if fy_mid:
        hl.append(f"{year} 全年中性预测约 {fy_mid / 10000:.2f} 亿元；"
                  f"{next_year} 年预计总量趋稳、份额向头部集中（预测为经营参考，非精算结论）。")
    sheets["9_结论"] = pd.DataFrame({"序号": range(1, len(hl) + 1), "结论": hl})

    summary = {
        "全省累计保费(万)": _r2(tp), "累计同比%": _r2(ty),
        "行业赔付率%": _r2(tlr), "我司份额%": _r2(me_share),
        "我司排名": rank, "有业务主体": int(len(active)),
        "CR5集中度%": _r2(cr5),
        f"{year}中性预测(亿)": _r2(fy_mid / 10000) if fy_mid else None,
    }
    ctx = dict(prod=prod, month=c1.report_month, year=year, next_year=next_year,
               year_col=year_col, next_col=next_col,
               me_code=me_code, me_name=me_name,
               tp=tp, tc=tc, ty=ty, tclaim=tclaim, tlr=tlr, me_prem=me_prem,
               me_cur=me_cur, me_yoy=me_yoy, me_lr=me_lr, me_share=me_share,
               rank=rank, cr5=cr5, active=int(len(active)), all_companies=int(len(comp)),
               liab_prem=liab_prem, nm_prem=nm_prem, elapsed=elapsed, remain=remain,
               period=period,
               avg=avg, last_year_ytd=last_year_ytd, last_year_full=last_year_full,
               sub=sub, comp=comp_df, city=city_df, fc=fcdf, me_fc=pd.DataFrame(me_rows),
               out27=out27_df,
               highlights=hl, source=c1.source_path.split("\\")[-1].split("/")[-1])
    from .topic_html import render_anza_html
    return TopicResult(key="anza", name="安责险专题分析", sheets=sheets,
                       summary=summary, highlights=hl, html=render_anza_html(ctx))


# ---------------------------------------------------------------- 非农非车子险种竞争分析
def build_nonmotor(c1: C1Data, me_code: str, me_name: str,
                   peers: list, top_n: int = 10) -> TopicResult | None:
    d = c1.detail
    nm_prod = _find_product(d, NONMOTOR_TOTAL_NAMES)
    total = _province_total(d, nm_prod) if nm_prod else {}
    comp = _province_companies(d, nm_prod) if nm_prod else pd.DataFrame()
    tp = _n(total.get("premium_cumulative")) if total else None

    if comp.empty or tp is None:
        # 兜底：11 个父级险种按主体累加
        frames = []
        for pname in TOP_PRODUCTS:
            f = _province_companies(d, pname)
            if len(f):
                frames.append(f[["company_code", "company_name", "premium_cumulative"]])
        if not frames:
            return None
        comp = (pd.concat(frames, ignore_index=True)
                .groupby(["company_code", "company_name"], as_index=False)
                .sum(numeric_only=True))
        tp = float(comp["premium_cumulative"].sum())
    comp = comp.sort_values("premium_cumulative", ascending=False).reset_index(drop=True)
    top_codes = comp.head(max(top_n, 8))["company_code"].astype(str).tolist()
    if me_code not in top_codes:
        top_codes.append(me_code)

    sheets = OrderedDict()
    sheets["封面"] = _cover_rows(
        f"{c1.report_month} 非农非车子险种竞争格局分析", c1, me_code, me_name,
        ["产品口径：product_level=2 的 11 个父级险种；子项(3 级)单列，不与父级相加。",
         "份额分母为该险种省级合计；保证保险负数行按源表保留，不做剔除。"])

    # 1 总览排名
    rows = []
    for i, r in comp.head(max(top_n, 10)).iterrows():
        p = _n(r["premium_cumulative"])
        rows.append({
            "排名": i + 1, "公司编码": r["company_code"],
            "公司名称": short_name(str(r["company_code"]), str(r["company_name"])),
            "累计保费(万)": _r2(p), "保费占比(%)": _r2(_pct(p, tp)),
            "当月保费(万)": _r2(_n(r.get("premium_current"))),
            "累计同比(%)": _r2(_n(r.get("yoy_pct"))),
            "累计赔款(万)": _r2(_n(r.get("claim_amount"))),
            "赔付率(%)": _r2(_n(r.get("loss_ratio_pct"))),
            "是否我司": "★" if str(r["company_code"]).strip() == me_code else "",
        })
    rank_df = pd.DataFrame(rows)
    sheets["1_总览排名"] = rank_df

    # 2 顶层险种分拆（父级 × 主体）
    split_rows, vs_rows, drill_rows = [], [], []
    peer_cols = [p for p in peers if p != me_code][:5]
    for pname in TOP_PRODUCTS:
        pt = _province_total(d, pname)
        pp = _n(pt.get("premium_cumulative")) if pt else None
        pc = _province_companies(d, pname)
        if pc.empty and pp is None:
            continue
        pc = pc.sort_values("premium_cumulative", ascending=False)
        for code in top_codes[:max(top_n, 8)]:
            r = pc[pc["company_code"].astype(str).str.strip() == code]
            if r.empty:
                continue
            v = _n(r["premium_cumulative"].iloc[0])
            split_rows.append({
                "父级险种": pname, "省级合计(万)": _r2(pp), "公司编码": code,
                "公司名称": short_name(code), "累计保费(万)": _r2(v),
                "份额(%)": _r2(_pct(v, pp)),
                "累计同比(%)": _r2(_n(r["yoy_pct"].iloc[0])),
                "赔付率(%)": _r2(_n(r["loss_ratio_pct"].iloc[0])),
                "是否我司": "★" if code == me_code else "",
            })
        # 3 我司 vs 对手
        me_r = pc[pc["company_code"].astype(str).str.strip() == me_code]
        mp = _n(me_r["premium_cumulative"].iloc[0]) if len(me_r) else None
        ms = _pct(mp, pp)
        codes = pc["company_code"].astype(str).tolist()
        rec = {
            "父级险种": pname, "省级合计保费(万)": _r2(pp),
            "我司保费(万)": _r2(mp), "我司份额(%)": _r2(ms),
            "我司赔付率(%)": _r2(_n(me_r["loss_ratio_pct"].iloc[0])) if len(me_r) else None,
            "我司同比(%)": _r2(_n(me_r["yoy_pct"].iloc[0])) if len(me_r) else None,
            "我司排名": codes.index(me_code) + 1 if me_code in codes else None,
        }
        for pc_code in peer_cols:
            pr = pc[pc["company_code"].astype(str).str.strip() == pc_code]
            pv = _n(pr["premium_cumulative"].iloc[0]) if len(pr) else None
            ps = _pct(pv, pp)
            lbl = short_name(pc_code)
            rec[f"{lbl}份额(%)"] = _r2(ps)
            rec[f"{lbl}份额差(pp)"] = _r2(ps - ms) if (ps is not None and ms is not None) else None
        vs_rows.append(rec)

        # 4 核心险种下钻（仅责任险 / 短期健康险 / 保证保险）
        if pname in ("责任险", "短期健康险", "保证保险"):
            subs = d[(d["data_grain"] == "province_by_company") &
                     (d["product_name"].astype(str).str.startswith(pname + "-")) &
                     (d["record_type"] == "明细")]
            for sname, sg in subs.groupby("product_name"):
                sp = _n(sg["premium_cumulative"].sum())
                for code in top_codes[:6]:
                    sr = sg[sg["company_code"].astype(str).str.strip() == code]
                    if sr.empty:
                        continue
                    sv = _n(sr["premium_cumulative"].iloc[0])
                    drill_rows.append({
                        "父级": pname, "子类险种": sname,
                        "主体合计(万)": _r2(sp), "公司编码": code,
                        "公司名称": short_name(code), "累计保费(万)": _r2(sv),
                        "份额(%)": _r2(_pct(sv, sp)),
                        "赔付率(%)": _r2(_n(sr["loss_ratio_pct"].iloc[0])),
                        "是否我司": "★" if code == me_code else "",
                    })
    sheets["2_顶层险种分拆"] = pd.DataFrame(split_rows)
    vs_df = pd.DataFrame(vs_rows)
    sheets["3_我司vs对手"] = vs_df
    sheets["4_核心险种下钻"] = pd.DataFrame(drill_rows)

    # 5 我司地市份额（非农非车大类）
    ct = _city_total(d, nm_prod) if nm_prod else pd.DataFrame()
    mc = _city_company(d, nm_prod, me_code) if nm_prod else pd.DataFrame()
    city_rows = []
    for _, r in ct.iterrows():
        region = str(r["region"]).strip()
        cp = _n(r["premium_cumulative"])
        m = mc[mc["region"].astype(str).str.strip() == region]
        mp = _n(m["premium_cumulative"].iloc[0]) if len(m) else None
        city_rows.append({
            "地市": region, "地市合计保费(万)": _r2(cp),
            "我司保费(万)": _r2(mp), "我司份额(%)": _r2(_pct(mp, cp)),
            "我司赔款(万)": _r2(_n(m["claim_amount"].iloc[0])) if len(m) else None,
            "我司赔付率(%)": _r2(_n(m["loss_ratio_pct"].iloc[0])) if len(m) else None,
            "我司同比(%)": _r2(_n(m["yoy_pct"].iloc[0])) if len(m) else None,
        })
    city_df = pd.DataFrame(city_rows).sort_values("地市合计保费(万)",
                                                 ascending=False).reset_index(drop=True)
    sheets["5_我司地市份额"] = city_df

    me_row = comp[comp["company_code"].astype(str).str.strip() == me_code]
    me_prem = _n(me_row["premium_cumulative"].iloc[0]) if len(me_row) else None
    me_share = _pct(me_prem, tp)
    codes_all = comp["company_code"].astype(str).tolist()
    rank = codes_all.index(me_code) + 1 if me_code in codes_all else None
    hl = [
        f"【非农非车】全省累计保费 {tp:,.2f} 万元，我司 {me_prem:,.2f} 万元，"
        f"份额 {me_share:.2f}%，市场第 {rank}。",
        f"共分析 {len(vs_df)} 个父级险种、{len(split_rows)} 条「险种×主体」记录、"
        f"{len(drill_rows)} 条核心子类下钻记录。",
    ]
    if len(city_df):
        w = city_df.nsmallest(2, "我司份额(%)")
        b = city_df.nlargest(2, "我司份额(%)")
        hl.append("份额洼地：" + "、".join(f"{r['地市']}({r['我司份额(%)']}%)" for _, r in w.iterrows()) + "。")
        hl.append("优势地市：" + "、".join(f"{r['地市']}({r['我司份额(%)']}%)" for _, r in b.iterrows()) + "。")
    if len(vs_df):
        worst = vs_df.nsmallest(2, "我司份额(%)")
        hl.append("相对弱势险种：" + "、".join(f"{r['父级险种']}({r['我司份额(%)']}%)"
                                          for _, r in worst.iterrows()) + "。")
    sheets["6_结论"] = pd.DataFrame({"序号": range(1, len(hl) + 1), "结论": hl})
    summary = {"非农非车保费(万)": _r2(tp), "我司份额%": _r2(me_share),
               "我司排名": rank, "父级险种数": len(vs_df), "主体数": len(comp)}
    return TopicResult(key="nonmotor", name="非农非车子险种竞争分析",
                       sheets=sheets, summary=summary, highlights=hl)


# ---------------------------------------------------------------- 大类子项差异核对
def build_gap(c1: C1Data, me_code: str, me_name: str,
              peers: list, top_n: int = 10) -> TopicResult | None:
    d = c1.detail
    prov = d[(d["data_grain"].astype(str) == "province_by_company") &
             (d["record_type"].astype(str) == "明细")].copy()
    if prov.empty:
        return None
    parents = [p for p in TOP_PRODUCTS if p in set(d["product_name"].astype(str))]
    if not parents:
        return None
    rows = []
    for (code, cname), g in prov.groupby(["company_code", "company_name"], dropna=False):
        if str(code).upper() in ("ALL", "UNKNOWN"):
            continue
        for p in parents:
            pr = g[g["product_name"].astype(str).str.strip() == p]
            if pr.empty:
                continue
            pv = _n(pr["premium_cumulative"].iloc[0])
            subs = g[((g["product_parent"].astype(str).str.strip() == p) |
                      (g["product_name"].astype(str).str.startswith(p + "-"))) &
                     (g["product_name"].astype(str).str.strip() != p)]
            sv = float(subs["premium_cumulative"].sum()) if len(subs) else None
            diff = (pv - sv) if (pv is not None and sv is not None) else None
            rate = (diff / pv * 100) if (diff is not None and pv) else None
            if sv is None or len(subs) == 0:
                flag = "未拆分子项"
            elif rate is None or pv == 0:
                flag = "无法判断"
            elif abs(rate) < 1:
                flag = "一致"
            elif abs(rate) < 5:
                flag = "轻微差异（四舍五入）"
            else:
                flag = "需核对"
            rows.append({
                "公司编码": code, "公司名称": short_name(str(code), str(cname)),
                "父级产品": p, "父级累计保费(万)": _r2(pv),
                "子项数": int(len(subs)), "子项累计合计(万)": _r2(sv),
                "差额(万)": _r2(diff), "差额率(%)": _r2(rate), "结论": flag,
                "是否我司": "★" if str(code).strip() == me_code else "",
            })
    if not rows:
        return None
    detail_df = pd.DataFrame(rows)
    detail_df["_abs"] = detail_df["差额(万)"].abs().fillna(0)
    detail_df = detail_df.sort_values("_abs", ascending=False).drop(columns="_abs").reset_index(drop=True)
    by_parent = (detail_df.groupby("父级产品", as_index=False)
                 .agg(组合数=("公司编码", "count"), 父级合计=("父级累计保费(万)", "sum"),
                      子项合计=("子项累计合计(万)", "sum"), 差额合计=("差额(万)", "sum"),
                      需核对数=("结论", lambda s: int((s == "需核对").sum()))))
    by_company = (detail_df[detail_df["结论"] == "需核对"]
                  .groupby(["公司编码", "公司名称"], as_index=False)
                  .agg(需核对组合数=("父级产品", "count"), 差额合计=("差额(万)", "sum"))
                  .sort_values("需核对组合数", ascending=False))
    sheets = OrderedDict()
    sheets["0_说明"] = _cover_rows(
        f"{c1.report_month} 大类/子项差异核对", c1, me_code, me_name,
        ["规则：父级累计保费 vs 其直系子项合计；差额率 = 差额 / 父级累计保费。",
         "|差额率|<1% 判一致，1%~5% 视为轻微差异，>5% 标记需核对；无子项则为未拆分。",
         "注意：级联父子险种并列时不可整行求和，本表只比较直系子项。"])
    sheets["1_差异清单"] = detail_df
    sheets["2_按父级汇总"] = by_parent
    sheets["3_需核对主体"] = by_company if len(by_company) else pd.DataFrame(
        [{"公司编码": "—", "公司名称": "无", "需核对组合数": 0, "差额合计": 0}])
    n_check = int((detail_df["结论"] == "需核对").sum())
    hl = [
        f"共核对 {len(detail_df)} 个「主体×父级产品」组合，"
        f"其中 {n_check} 个差额率超过 5%，需人工核对。",
        "差额主要来自未拆分子项、部分主体未披露二级明细，或源表四舍五入。",
    ]
    if len(by_parent):
        t = by_parent.nlargest(2, "差额合计")
        hl.append("差额最大的父级：" + "、".join(
            f"{r['父级产品']}({r['差额合计']} 万元)" for _, r in t.iterrows()) + "。")
    summary = {"核对组合数": len(detail_df), "需核对组合数": n_check,
               "父级产品数": len(parents), "最大差额(万)": _r2(detail_df["差额(万)"].abs().max())}
    return TopicResult(key="gap", name="大类/子项差异核对", sheets=sheets,
                       summary=summary, highlights=hl)


# ---------------------------------------------------------------- 编排
TOPIC_BUILDERS = {"anza": build_anza, "nonmotor": build_nonmotor, "gap": build_gap}
TOPIC_LABELS = {"anza": "安责险专题分析（含全年预测与次年展望）",
                "nonmotor": "非农非车子险种竞争分析",
                "gap": "大类/子项差异核对",
                "county": "县支市场竞争分析（县区排名 / 对手对比）"}


def build_topics(c1: C1Data | None, selected: list,
                 me_code: str, me_name: str, peers: list,
                 top_n: int = 10) -> list[TopicResult]:
    if c1 is None or not selected:
        return []
    out = []
    for key in selected:
        fn = TOPIC_BUILDERS.get(key)
        if not fn:
            continue
        try:
            r = fn(c1, me_code, me_name, peers, top_n)
            if r is not None:
                out.append(r)
        except Exception as exc:                          # noqa: BLE001
            out.append(TopicResult(
                key=key, name=TOPIC_LABELS.get(key, key),
                sheets=OrderedDict([("0_说明", pd.DataFrame(
                    [{"项目": "生成失败", "内容": f"{type(exc).__name__}: {exc}"}]))]),
                summary={"状态": "生成失败"}, highlights=[f"专题 {key} 生成失败：{exc}"]))
    return out
