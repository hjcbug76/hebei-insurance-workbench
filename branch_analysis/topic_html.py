# -*- coding: utf-8 -*-
"""安责险专题 HTML 报告渲染（自包含、离线、无任何 CDN 依赖）。

版式参考 anzer-report-202609.html：米白底 / 深蓝主色 / 金色强调，
章节为 核心结论 → 市场现状 → 竞争格局 → 我司定位 → 2026 预测 → 2027 展望 → 口径说明。
图表用纯 CSS 条形图实现，避免引入 ECharts 等外部资源。
"""
from __future__ import annotations

from datetime import datetime

CSS = """
:root{--bg:#FBFAF7;--bg2:#F2F0EA;--ink:#1B1B1B;--muted:#6E6A62;--rule:#DAD6CC;
--accent:#1F3864;--accent2:#B8860B;--danger:#A63D2F;--ok:#1E7A4C;}
*{box-sizing:border-box}html{scroll-behavior:smooth}
body{margin:0;background:var(--bg);color:var(--ink);font-size:15px;line-height:1.75;
font-family:"Microsoft YaHei","PingFang SC","Source Han Sans SC",Arial,sans-serif}
.page{max-width:960px;margin:0 auto;padding:0 28px 80px}
.cover{padding:70px 0 44px;border-bottom:3px solid var(--accent);margin-bottom:48px}
.kicker{font-size:.78rem;letter-spacing:.16em;color:var(--accent2);font-weight:700;margin-bottom:16px}
.cover h1{font-size:2.35rem;line-height:1.28;margin:0 0 16px;color:var(--accent);font-weight:700}
.cover .sub{font-size:1rem;color:var(--muted);margin:0 0 26px;max-width:720px}
.meta{display:flex;flex-wrap:wrap;gap:10px 26px;font-size:.83rem;color:var(--muted);
border-top:1px solid var(--rule);padding-top:16px}
.meta b{color:var(--ink);font-weight:600}
h2{font-size:1.35rem;color:var(--accent);margin:58px 0 20px;padding-bottom:9px;
border-bottom:2px solid var(--accent);display:flex;align-items:baseline;gap:13px}
h2 .no{font-family:Consolas,monospace;font-size:.82rem;color:var(--accent2);font-weight:400}
h3{font-size:1.05rem;margin:30px 0 12px;color:var(--ink)}
p{margin:0 0 15px}strong{font-weight:700}mark{background:none;color:var(--accent2);font-weight:700}
.kpi-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:13px;margin:8px 0 30px}
.kpi{background:var(--bg2);border-left:3px solid var(--accent);padding:16px 15px}
.kpi .v{font-size:1.6rem;font-weight:700;color:var(--accent);line-height:1.15}
.kpi .v.warn{color:var(--danger)}.kpi .v.gold{color:var(--accent2)}
.kpi .l{font-size:.76rem;color:var(--muted);margin-top:6px;line-height:1.4}
.callout{border-left:4px solid var(--accent2);background:var(--bg2);padding:16px 20px;margin:22px 0}
.callout .tag{display:block;font-size:.72rem;letter-spacing:.1em;color:var(--accent2);
font-weight:700;margin-bottom:6px}.callout p:last-child{margin-bottom:0}
.table-wrap{overflow-x:auto;margin:20px 0;border:1px solid var(--rule);max-height:620px}
table{border-collapse:collapse;width:100%;font-size:.85rem;background:#fff}
thead th{background:var(--accent);color:#fff;font-weight:600;padding:9px 11px;
text-align:left;white-space:nowrap;font-size:.8rem}
tbody td{padding:8px 11px;border-bottom:1px solid var(--rule);white-space:nowrap}
tbody tr:last-child td{border-bottom:none}tbody tr:hover{background:var(--bg2)}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
tr.me td{background:#FBF4E0;font-weight:700}tr.me td:first-child{border-left:3px solid var(--accent2)}
tr.total td{background:var(--bg2);font-weight:700}
.pos{color:var(--ok)}.neg{color:var(--danger)}
.bars{margin:24px 0;background:#fff;border:1px solid var(--rule);padding:18px 20px}
.bar-row{display:grid;grid-template-columns:130px 1fr 92px;gap:12px;align-items:center;margin:9px 0;font-size:.83rem}
.bar-track{background:var(--bg2);height:18px;border-radius:3px;overflow:hidden}
.bar-fill{height:100%;background:#33558C;border-radius:3px}
.bar-row.me .bar-fill{background:var(--accent2)}
.bar-row .val{text-align:right;font-variant-numeric:tabular-nums;color:var(--muted)}
.footnote{font-size:.78rem;color:var(--muted)}
ul,ol{padding-left:1.3rem}li{margin-bottom:7px}
footer{margin-top:66px;padding-top:24px;border-top:2px solid var(--accent);
font-size:.8rem;color:var(--muted)}
@media(max-width:820px){.kpi-grid{grid-template-columns:repeat(2,1fr)}.cover h1{font-size:1.8rem}
.bar-row{grid-template-columns:100px 1fr 80px}}
@media print{body{background:#fff}.table-wrap{overflow:visible;max-height:none}h2{page-break-after:avoid}}
"""


def _f(v, d=2):
    if v is None:
        return "—"
    try:
        if v != v:                                        # NaN
            return "—"
        return f"{float(v):,.{d}f}"
    except (TypeError, ValueError):
        return str(v)


def _tbl(headers, rows, me_flags=None, total_flags=None) -> str:
    th = "".join(f"<th>{h}</th>" for h in headers)
    body = []
    for i, row in enumerate(rows):
        cls = " class='me'" if me_flags and me_flags[i] else (
            " class='total'" if total_flags and total_flags[i] else "")
        body.append("<tr" + cls + ">" + "".join(f"<td>{c}</td>" for c in row) + "</tr>")
    return ("<div class='table-wrap'><table><thead><tr>" + th +
            "</tr></thead><tbody>" + "".join(body) + "</tbody></table></div>")


def _bars(items, me_key=None) -> str:
    """items: [(label, value, display)]"""
    valid = [v for _, v, _ in items if v]
    mx = max(valid) if valid else 1
    rows = []
    for label, v, disp in items:
        v = 0 if (v is None or v != v) else v
        w = max(1, v / mx * 100)
        cls = " class='bar-row me'" if label == me_key else " class='bar-row'"
        rows.append(f"<div{cls}><span>{label}</span>"
                    f"<div class='bar-track'><div class='bar-fill' style='width:{w:.1f}%'></div></div>"
                    f"<span class='val'>{disp}</span></div>")
    return "<div class='bars'>" + "".join(rows) + "</div>"


def render_anza_html(c: dict) -> str:
    tp, tc, ty = c["tp"], c["tc"], c["ty"]
    tlr, tclaim = c["tlr"], c["tclaim"]
    me_prem, me_share, me_yoy, me_lr = c["me_prem"], c["me_share"], c["me_yoy"], c["me_lr"]
    rank, cr5 = c["rank"], c["cr5"]
    month, me_name, me_code = c["month"], c["me_name"], c["me_code"]
    year, next_year = c["year"], c["next_year"]
    year_col, next_col = c["year_col"], c["next_col"]
    period = c["period"]

    out = [
        "<!DOCTYPE html><html lang='zh-CN'><head><meta charset='UTF-8'>",
        "<meta name='viewport' content='width=device-width,initial-scale=1.0'>",
        f"<title>{month} 安责险市场分析与全年预测</title><style>{CSS}</style></head><body><div class='page'>",
        "<header class='cover'><div class='kicker'>财险 · 非车险细粒度专题分析</div>",
        f"<h1>安责险市场分析与<br>{year} 全年及 {next_year} 年展望</h1>",
        f"<p class='sub'>基于 {month} 分险种明细数据，聚焦安全生产责任保险（监管口径产品名："
        f"<strong>{c['prod']}</strong>）的市场格局、我司定位、全年收官预测与中期展望。</p>",
        "<div class='meta'>"
        f"<span><b>数据截止</b> {month}</span>"
        f"<span><b>数据源</b> {c['source']}</span>"
        "<span><b>口径</b> 累计保费 / 省级 · 地市级</span>"
        "<span><b>单位</b> 万元</span>"
        f"<span><b>编制</b> {datetime.now().strftime('%Y-%m-%d')}</span>"
        "</div></header>",
    ]

    # 00 核心结论
    out.append("<h2><span class='no'>00</span>核心结论</h2><div class='kpi-grid'>")
    kpis = [
        (_f(tp / 10000, 2) + " 亿" if tp else "—", f"全省累计保费<br>{_f(tp)} 万元", ""),
        (_f(ty) + "%" if ty is not None else "—", "累计同比", "warn" if ty and ty < 0 else ""),
        (_f(tlr) + "%" if tlr is not None else "—", "行业简单赔付率", "warn"),
        (_f(me_share) + "%" if me_share is not None else "—",
         f"我司份额 · 全省第 {rank}<br>{_f(me_prem)} 万元", "gold"),
    ]
    for v, l, cls in kpis:
        out.append(f"<div class='kpi'><div class='v {cls}'>{v}</div><div class='l'>{l}</div></div>")
    out.append("</div><div class='callout'><span class='tag'>核心判断</span>")
    for h in c["highlights"][:3]:
        out.append(f"<p>{h}</p>")
    out.append("</div>")

    # 01 市场现状
    out.append("<h2><span class='no'>01</span>市场现状：规模、结构与质量</h2>")
    out.append(f"<p>截至 {month}，全省安责险累计保费 <mark>{_f(tp)} 万元</mark>，"
               f"占责任险 {_f(tp / c['liab_prem'] * 100) if c['liab_prem'] else '—'}%、"
               f"占非农非车险 {_f(tp / c['nm_prem'] * 100) if c['nm_prem'] else '—'}%。</p>")
    market_rows = [
        ["累计保费", _f(tp), "全部主体合计"],
        ["当月保费", _f(tc), f"占累计 {_f(tc / tp * 100) if (tc and tp) else '—'}%"],
        ["累计同比", _f(ty) + "%" if ty is not None else "—", "源表累计同比"],
        ["累计赔款", _f(tclaim), "—"],
        ["简单赔付率", _f(tlr) + "%" if tlr is not None else "—", "—"],
        ["有业务主体", str(c["active"]), f"共 {c['all_companies']} 家主体"],
        ["安责险 / 责任险", _f(tp / c["liab_prem"] * 100) + "%" if c["liab_prem"] else "—",
         f"责任险 {_f(c['liab_prem'])} 万元"],
        ["安责险 / 非农非车", _f(tp / c["nm_prem"] * 100) + "%" if c["nm_prem"] else "—",
         f"非农非车 {_f(c['nm_prem'])} 万元"],
    ]
    out.append(_tbl(["指标", "数值", "说明"], market_rows))

    sub = c["sub"]
    out.append("<h3>责任险子类横向对比</h3>")
    if len(sub):
        srows, flags = [], []
        for _, r in sub.iterrows():
            srows.append([r["子类险种"], _f(r["累计保费(万)"]), _f(r["占责任险(%)"]) + "%",
                          _f(r["累计同比(%)"]) + "%" if r["累计同比(%)"] == r["累计同比(%)"] else "—",
                          _f(r["简单赔付率(%)"]) + "%" if r["简单赔付率(%)"] == r["简单赔付率(%)"] else "—"])
            flags.append(bool(r.get("是否安责险", "")))
        out.append(_tbl(["子类", "累计保费(万)", "占比(%)", "累计同比(%)", "简单赔付率(%)"],
                        srows, me_flags=flags))
    out.append("<p class='footnote'>注：父级与子项为层级关系，不相加；部分主体未拆分至子类的余额会形成差额。</p>")

    # 02 竞争格局
    out.append(f"<h2><span class='no'>02</span>竞争格局：CR5 {_f(cr5)}%，头部集中</h2>")
    comp = c["comp"]
    crows, cflags, bars = [], [], []
    for _, r in comp.head(10).iterrows():
        name = str(r["公司名称"])
        is_me = bool(r["是否我司"])
        crows.append([str(r["排名"]), name + ("（我司）" if is_me else ""),
                      _f(r["累计保费(万)"]), _f(r["份额(%)"]) + "%", _f(r["当月保费(万)"]),
                      _f(r["累计同比(%)"]) + "%" if r["累计同比(%)"] == r["累计同比(%)"] else "—",
                      _f(r["赔付率(%)"]) + "%" if r["赔付率(%)"] == r["赔付率(%)"] else "—"])
        cflags.append(is_me)
        bars.append((name, r["累计保费(万)"] or 0, _f(r["份额(%)"]) + "%"))
    out.append(_tbl(["排名", "公司", "累计保费(万)", "份额", "当月(万)", "累计同比", "赔付率"],
                    crows, me_flags=cflags))
    out.append("<h3>TOP10 主体份额分布（我司金色高亮）</h3>")
    out.append(_bars(bars, me_key=(str(comp[comp["是否我司"] == "★"]["公司名称"].iloc[0])
                                   if (comp["是否我司"] == "★").any() else None)))

    # 03 我司定位
    out.append("<h2><span class='no'>03</span>我司定位</h2>")
    vs_rows = [
        ["累计保费(万)", _f(me_prem), _f(tp), "—"],
        ["市场份额", _f(me_share) + "%" if me_share is not None else "—", "100.00%", f"第 {rank} 位"],
        ["累计同比", _f(me_yoy) + "%" if me_yoy is not None else "—",
         _f(ty) + "%" if ty is not None else "—",
         f"{_f(me_yoy - ty, 2)}pp" if (me_yoy is not None and ty is not None) else "—"],
        ["简单赔付率", _f(me_lr) + "%" if me_lr is not None else "—",
         _f(tlr) + "%" if tlr is not None else "—",
         f"{_f(me_lr - tlr, 2)}pp" if (me_lr is not None and tlr is not None) else "—"],
    ]
    out.append(_tbl(["指标", f"我司 {me_code}", "行业", "差异"], vs_rows))
    city = c["city"]
    out.append("<h3>地市分布与份额缺口</h3>")
    if len(city):
        rows, flags = [], []
        for _, r in city.iterrows():
            rows.append([r["地市"], _f(r["地市合计(万)"]), _f(r["我司(万)"]),
                         _f(r["我司份额(%)"]) + "%" if r["我司份额(%)"] == r["我司份额(%)"] else "—",
                         _f(r["份额差(pp)"]) + "pp" if r["份额差(pp)"] == r["份额差(pp)"] else "—",
                         _f(r["我司同比(%)"]) + "%" if r["我司同比(%)"] == r["我司同比(%)"] else "—",
                         str(r["标注"] or "")])
            flags.append(str(r["标注"] or "") == "重点缺口")
        out.append(_tbl(["地市", "地市合计(万)", "我司(万)", "我司份额", "份额差", "我司同比", "标注"],
                        rows, me_flags=flags))
        cbar = [(str(r["地市"]), r["地市合计(万)"] or 0,
                 _f(r["我司份额(%)"]) + "%") for _, r in city.head(12).iterrows()]
        out.append(_bars(cbar))

    # 04 预测
    out.append(f"<h2><span class='no'>04</span>{year} 全年预测：三情景外推</h2>")
    out.append(f"<p>方法：全年 = 前 {c['elapsed']} 月累计 + {period}预测。依据月均与当月水平设定三档情景；"
               f"前 {c['elapsed']} 月月均 {_f(c['avg'])} 万元，当月 {_f(tc)} 万元，"
               f"上年同期按累计同比反推为 {_f(c['last_year_ytd'])} 万元。</p>")
    fc = c["fc"]
    frows, fflags = [], []
    for _, r in fc.iterrows():
        frows.append([r["情景"], r[f"{period} 月均假设"], _f(r[f"{period} 保费(万)"]),
                      _f(r["全年保费(万)"]), _f(r["折合(亿元)"]),
                      _f(r["全年同比(%)"]) + "%" if r["全年同比(%)"] == r["全年同比(%)"] else "—"])
        fflags.append("中性" in str(r["情景"]))
    out.append(_tbl(["情景", f"{period} 月均假设", f"{period} 保费(万)", "全年保费(万)", "折合(亿元)", "全年同比"],
                    frows, me_flags=fflags))
    me_fc = c["me_fc"]
    if len(me_fc):
        out.append("<h3>我司全年预测</h3>")
        out.append(_tbl(["情景", f"{period} 假设", "全年保费(万)", "对应份额", "判断依据"],
                        [[r["情景"], r[f"{period} 假设"], _f(r["全年保费(万)"]),
                          _f(r["对应份额(%)"]) + "%" if r["对应份额(%)"] == r["对应份额(%)"] else "—",
                          r["判断依据"]] for _, r in me_fc.iterrows()],
                        me_flags=[str(r["情景"]) == "中性" for _, r in me_fc.iterrows()]))
    out.append("<p class='footnote'>预测为基于单期数据的经营参考，非精算结论；"
               "当月含季末冲量，中性情景采用月均口径。</p>")

    # 05 次年展望
    out.append(f"<h2><span class='no'>05</span>{next_year} 年展望</h2>")
    o = c["out27"]
    out.append(_tbl(["指标", f"{year}（预测）", f"{next_year}（预测）", "变化判断"],
                    [[str(r["指标"]), str(r[year_col]), str(r[next_col]),
                      str(r["变化判断"])] for _, r in o.iterrows()]))
    out.append("<p>中期判断：市场从「规模收缩」转入「结构调整」，保费总量趋稳，"
               "业务向低赔付、高服务能力的头部机构集中；应优先修补份额洼地。</p>")

    # 口径
    out.append("<h2><span class='no'>06</span>口径与来源</h2><ul>"
               "<li>份额 = 我司保费 ÷ 省级合计（record_type=合计 / company_code=ALL）；合计行不参与明细求和。</li>"
               "<li>父级险种与子类为层级关系，<strong>不相加</strong>；金额单位万元，比率为百分数数值。</li>"
               "<li>同比、赔付率取源表披露值；空值为未提供（null），不等价于 0。</li>"
               f"<li>预测采用剩余月份外推法，假设剩余期占上年全年 "
               f"{round(0.24 * c['remain'] / 3.0 * 100, 1)}%；仅供经营参考。</li>"
               f"<li>数据源：{c['source']}；由「财险地市三险分析器」于 "
               f"{datetime.now().strftime('%Y-%m-%d %H:%M')} 本地生成，全程离线。</li></ul>")
    out.append(f"<footer>财险地市三险分析器 · C1 细粒度专题 · {month} · "
               "本报告由本地程序自动生成，数据不离开本机。</footer>")
    out.append("</div></body></html>")
    return "".join(out)
