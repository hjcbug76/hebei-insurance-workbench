# -*- coding: utf-8 -*-
"""自包含离线 HTML 分析报告（米白底 / 深蓝 / 金色，纯 CSS 图表，无任何 CDN）。

版式沿用「财险地市三险分析器 v2.2」专题报告风格：
封面 KPI → 核心结论 → 市场总览 → 我司定位 → 地市竞争 → 新能源专题 →
新车定价 → 家用车结构 → 起保口径 → 强弱诊断 → 口径来源。
"""
from __future__ import annotations

from datetime import datetime
import re

import config as C


def _ctx(R):
    """v3.0：从 R 提取版本相关的动态上下文（周期、当期、标签、标题）。"""
    periods = R.get("periods", list(C.PERIODS_W))
    cur = R.get("cur", C.CUR_W)
    pdesc = R.get("period_desc", C.PERIOD_DESC_W)
    version = R.get("version", "weekly")
    iv = R.get("interval", {})
    # 从统计区间解析日期标签
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", str(iv.get("本期周") or iv.get("本期") or ""))
    if m:
        period_label = f"{m.group(1)}年{int(m.group(2))}月{int(m.group(3))}日 起"
    else:
        period_label = f"{datetime.now().strftime('%Y年%m月')}报告"
    ver_label = "月度版（含周）" if version == "monthly" else "周版"
    return {"periods": periods, "cur": cur, "pdesc": pdesc,
            "version": version, "label": period_label, "ver_label": ver_label,
            "active": periods.index("月") if "月" in periods else 0}


CSS = r"""
:root{--bg:#FBFAF7;--bg2:#F2F0EA;--ink:#1B1B1B;--muted:#6E6A62;--rule:#DAD6CC;
--accent:#1F3864;--accent2:#B8860B;--danger:#A63D2F;--ok:#1E7A4C;--line:#33558C;}
*{box-sizing:border-box}html{scroll-behavior:smooth}
body{margin:0;background:var(--bg);color:var(--ink);font-size:15px;line-height:1.72;
font-family:"Microsoft YaHei","PingFang SC","Source Han Sans SC",Arial,sans-serif}
.page{max-width:1040px;margin:0 auto;padding:0 30px 80px}
.cover{padding:64px 0 40px;border-bottom:3px solid var(--accent);margin-bottom:40px}
.kicker{font-size:.8rem;letter-spacing:.16em;color:var(--accent2);font-weight:700;margin-bottom:16px}
.cover h1{font-size:2.5rem;line-height:1.26;margin:0 0 16px;color:var(--accent);font-weight:700}
.cover .sub{font-size:1rem;color:var(--muted);margin:0 0 24px;max-width:780px}
.meta{display:flex;flex-wrap:wrap;gap:10px 26px;font-size:.83rem;color:var(--muted);
border-top:1px solid var(--rule);padding-top:16px}
.meta b{color:var(--ink);font-weight:600}
h2{font-size:1.4rem;color:var(--accent);margin:56px 0 20px;padding-bottom:9px;
border-bottom:2px solid var(--accent);display:flex;align-items:baseline;gap:13px}
h2 .no{font-family:Consolas,monospace;font-size:.85rem;color:var(--accent2);font-weight:400}
h3{font-size:1.07rem;margin:30px 0 12px;color:var(--ink)}
p{margin:0 0 15px}strong{font-weight:700}mark{background:none;color:var(--accent2);font-weight:700}
.tabs{display:flex;gap:8px;flex-wrap:wrap;margin:14px 0 6px}
.tab{border:1px solid var(--rule);border-bottom:none;background:var(--bg2);color:var(--muted);
padding:7px 16px;cursor:pointer;font-size:.85rem;border-radius:5px 5px 0 0;font-weight:600}
.tab.active{background:#fff;color:var(--accent);border-color:var(--accent);box-shadow:inset 0 3px 0 var(--accent)}
.panel{display:none}.panel.active{display:block}
.kpi-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:13px;margin:8px 0 26px}
.kpi{background:var(--bg2);border-left:3px solid var(--accent);padding:16px 15px}
.kpi .v{font-size:1.5rem;font-weight:700;color:var(--accent);line-height:1.15}
.kpi .v.warn{color:var(--danger)}.kpi .v.gold{color:var(--accent2)}.kpi .v.ok{color:var(--ok)}
.kpi .l{font-size:.76rem;color:var(--muted);margin-top:6px;line-height:1.45}
.kpi .d{font-size:.68rem;color:var(--muted);margin-top:3px}
.pri{display:inline-block;padding:2px 9px;border-radius:3px;font-size:.72rem;font-weight:700;color:#fff;white-space:nowrap}
.pri.p0{background:var(--danger)}.pri.p1{background:var(--accent2)}.pri.p2{background:var(--line)}
.action{border:1px solid var(--rule);border-left:4px solid var(--line);background:#fff;padding:14px 18px;margin:12px 0}
.action.p0{border-left-color:var(--danger)}.action.p1{border-left-color:var(--accent2)}.action.p2{border-left-color:var(--line)}
.action .ah{display:flex;align-items:center;gap:10px;margin-bottom:7px}
.action .at{font-weight:700;color:var(--accent);font-size:1rem}
.action .grid{display:grid;grid-template-columns:1fr 1fr;gap:4px 20px;font-size:.83rem;margin-top:6px}
.action .grid b{color:var(--ink)}
.action .kv{font-size:.83rem;margin:3px 0}.action .kv b{color:var(--accent);display:inline-block;min-width:52px}
.check-ok{color:var(--ok);font-weight:700}.check-warn{color:var(--danger);font-weight:700}
.quad{display:inline-block;padding:2px 9px;border-radius:10px;font-size:.74rem;font-weight:700;white-space:nowrap}
.quad.g{background:#E4F2EA;color:var(--ok)}.quad.r{background:#F7E6E2;color:var(--danger)}
.callout{border-left:4px solid var(--accent2);background:var(--bg2);padding:16px 22px;margin:22px 0}
.callout .tag{display:block;font-size:.72rem;letter-spacing:.1em;color:var(--accent2);
font-weight:700;margin-bottom:8px}.callout ul{margin:0;padding-left:1.2rem}.callout li{margin-bottom:8px}
.callout p:last-child{margin-bottom:0}
.table-wrap{overflow-x:auto;margin:18px 0;border:1px solid var(--rule);max-height:640px;background:#fff}
table{border-collapse:collapse;width:100%;font-size:.86rem}
thead th{background:var(--accent);color:#fff;font-weight:600;padding:9px 11px;
text-align:left;white-space:nowrap;font-size:.8rem;position:sticky;top:0;z-index:1}
tbody td{padding:7px 11px;border-bottom:1px solid var(--rule);white-space:nowrap}
tbody tr:last-child td{border-bottom:none}tbody tr:hover{background:var(--bg2)}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
tr.me td{background:#FBF4E0;font-weight:700}tr.me td:first-child{border-left:3px solid var(--accent2)}
tr.total td{background:var(--bg2);font-weight:700}
.pos{color:var(--ok)}.neg{color:var(--danger)}
.bars{margin:22px 0;background:#fff;border:1px solid var(--rule);padding:18px 20px}
.bar-row{display:grid;grid-template-columns:150px 1fr 108px;gap:12px;align-items:center;margin:9px 0;font-size:.84rem}
.bar-track{background:var(--bg2);height:18px;border-radius:3px;overflow:hidden}
.bar-fill{height:100%;background:var(--line);border-radius:3px}
.bar-row.me .bar-fill,.bar-row.me .bar-track{background:var(--accent2)}
.bar-row .val{text-align:right;font-variant-numeric:tabular-nums;color:var(--muted)}
.legend{font-size:.78rem;color:var(--muted);margin:4px 0 0}
.footnote{font-size:.8rem;color:var(--muted)}
ul,ol{padding-left:1.35rem}li{margin-bottom:7px}
.badge{display:inline-block;padding:1px 8px;border-radius:10px;font-size:.72rem;font-weight:700}
.badge.warn{background:#F7E6E2;color:var(--danger)}.badge.ok{background:#E4F2EA;color:var(--ok)}
.badge.gold{background:#FBF1D8;color:var(--accent2)}
/* v3.1 最新周快报横幅 */
.trend-banner{border:1px solid var(--accent2);border-left:6px solid var(--accent2);
background:linear-gradient(135deg,#FDF8EA 0%,#F7F3E8 100%);padding:20px 26px;margin:0 0 36px;border-radius:4px}
.trend-banner .tb-head{display:flex;flex-wrap:wrap;align-items:center;gap:12px;margin-bottom:14px}
.trend-banner .tb-tag{font-size:.72rem;letter-spacing:.14em;font-weight:700;color:#fff;background:var(--accent2);padding:3px 10px;border-radius:3px}
.trend-banner .tb-period{font-size:.9rem;color:var(--accent);font-weight:700}
.trend-banner .tb-judge{font-size:.74rem;font-weight:700;padding:3px 11px;border-radius:11px;color:#fff}
.trend-banner .tb-judge.ok{background:var(--ok)}.trend-banner .tb-judge.bad{background:var(--danger)}
.trend-banner .tb-kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:6px 0 14px}
.trend-banner .tb-kpi{background:rgba(255,255,255,.72);border-left:3px solid var(--accent);padding:11px 13px}
.trend-banner .tb-kpi .v{font-size:1.22rem;font-weight:700;color:var(--accent);line-height:1.2}
.trend-banner .tb-kpi .l{font-size:.72rem;color:var(--muted);margin-top:4px}
.trend-banner .tb-kpi .d{font-size:.68rem;color:var(--accent2);margin-top:2px}
.trend-banner .tb-verdict{font-size:.88rem;color:var(--ink);margin:0 0 8px;line-height:1.7}
.trend-banner .tb-link{font-size:.78rem;color:var(--accent2);font-weight:700;text-decoration:none}
.trend-banner .tb-link:hover{text-decoration:underline}
@media(max-width:820px){.trend-banner .tb-kpis{grid-template-columns:repeat(2,1fr)}}
footer{margin-top:66px;padding-top:24px;border-top:2px solid var(--accent);
font-size:.8rem;color:var(--muted)}
@media(max-width:820px){.kpi-grid{grid-template-columns:repeat(2,1fr)}.cover h1{font-size:1.85rem}
.bar-row{grid-template-columns:96px 1fr 84px}}
@media print{body{background:#fff}.table-wrap{overflow:visible;max-height:none}h2{page-break-after:avoid}
.tab{display:none}.panel{display:block!important}}
"""


def _f(v, d=2):
    if v is None or (isinstance(v, float) and v != v):
        return "—"
    try:
        return f"{float(v):,.{d}f}"
    except (TypeError, ValueError):
        return str(v)


def _signed(v, d=2, unit="%"):
    if v is None or (isinstance(v, float) and v != v):
        return "—"
    return f"{v:+.{d}f}{unit}"


def _cls(v, reverse=False):
    """涨=红? 保险经营语境：同比正=绿(好), 负=红(差)。"""
    if v is None or v != v:
        return ""
    good = v > 0 if not reverse else v < 0
    return "pos" if good else ("neg" if v != 0 else "")


def _tbl(headers, rows, me_flags=None, total_flags=None, numcols=None):
    numcols = set(numcols or [])
    th = "".join(f"<th{' class=num' if i in numcols else ''}>{h}</th>" for i, h in enumerate(headers))
    body = []
    for i, row in enumerate(rows):
        cls = " class='me'" if me_flags and me_flags[i] else (" class='total'" if total_flags and total_flags[i] else "")
        tds = []
        for j, cell in enumerate(row):
            c = str(cell)
            if j in numcols and isinstance(cell, (int, float)):
                c = _f(cell)
            tds.append(f"<td class='num'>{c}</td>" if j in numcols else f"<td>{c}</td>")
        body.append("<tr" + cls + ">" + "".join(tds) + "</tr>")
    return ("<div class='table-wrap'><table><thead><tr>" + th +
            "</tr></thead><tbody>" + "".join(body) + "</tbody></table></div>")


def _bars(items, me_key=None, fmt=None, maxv=None):
    """items: [(label, value, display)]"""
    valid = [v for _, v, _ in items if v is not None and v == v]
    mx = maxv or (max(valid) if valid else 1)
    rows = []
    for label, v, disp in items:
        if v is None or v != v:
            v = 0
        w = max(1.2, v / mx * 100) if mx else 1.2
        gold = (label == me_key)
        cls = " class='bar-row me'" if gold else " class='bar-row'"
        rows.append(f"<div{cls}><span>{label}</span>"
                    f"<div class='bar-track'><div class='bar-fill' style='width:{w:.1f}%'></div></div>"
                    f"<span class='val'>{disp}</span></div>")
    return "<div class='bars'>" + "".join(rows) + "</div>"


def _render_trend_banner(R: dict) -> str:
    """封面下的醒目「最新周快报」横幅；无周数据时返回空串。"""
    tr = R.get("trend") or {}
    if not tr.get("available"):
        return ""
    judge_cls = "ok" if tr.get("tag_cls") == "ok" else "bad"
    kp = "".join(
        f"<div class='tb-kpi'><div class='v'>{v}</div><div class='l'>{l}</div>"
        f"<div class='d'>{d}</div></div>"
        for v, l, d in tr.get("kpis", []))
    return ("<div class='trend-banner'>"
            "<div class='tb-head'>"
            "<span class='tb-tag'>最新周追踪</span>"
            f"<span class='tb-period'>{tr['week_label']} ｜ 对比 {tr['month_label']}月报</span>"
            f"<span class='tb-judge {judge_cls}'>{tr.get('tag', '')}</span>"
            "</div>"
            f"<div class='tb-kpis'>{kp}</div>"
            f"<p class='tb-verdict'>{tr.get('verdict', '')}</p>"
            "<a class='tb-link' href='#trend-ch'>查看完整跨期趋势对比 ↓</a>"
            "</div>")


def _render_trend_chapter(R: dict) -> list:
    """v3.1 第 17 章：最新周 × 上月月报 跨期趋势对比。无周数据时返回空列表。"""
    tr = R.get("trend") or {}
    if not tr.get("available"):
        return []
    out = ["<h2 id='trend-ch'><span class='no'>16</span>最新周 × 上月月报：跨期趋势对比</h2>"]
    judge_cls = "ok" if tr.get("tag_cls") == "ok" else "bad"
    sig = " ".join(
        f"<span class='badge {'ok' if good else 'warn'}'>{txt}</span>" for txt, good in tr.get("signals", []))
    out.append(f"<p>本月度报告的数据基准为 <b>{tr['month_label']}月报</b>（年累计截至 "
               f"{tr['month_asof']}）；为反映<b>最新经营走势</b>，本章叠加行业最新周数据 "
               f"<b>{tr['week_label']}</b>（年累计截至 {tr['week_asof']}）。"
               f"两口径的「年度累计」是<b>同一条累计曲线上的两个时点</b>，份额 / 同比 / 排名 / "
               f"渗透率可直接比较；累计保费绝对额差额主要是时点推进的自然增长，不作增速解读。</p>")
    out.append(f"<div class='callout'><span class='tag'>趋势判断 · {tr.get('tag', '')}</span>"
               f"<p>{tr.get('verdict', '')}</p><p>{sig}</p></div>")

    out.append("<h3>1 年累计口径：两个时点的指标演进</h3>")
    out.append("<p class='footnote'>同一累计曲线的 10 月末与 11/15 两个时点。"
               "<b>份额 / 同比 / 排名 / CR5 / 渗透率</b>是时点无关指标，可判断趋势；"
               "累计保费（亿）的差额主要是多累计了 11 月上半月，<b>不代表增速</b>。</p>")
    out.append(_tbl([f"指标（年累计）", f"{tr['month_label']}月末（{tr['month_asof']}）",
                     f"最新（{tr['week_asof']}）", "变化", "判读"],
                    tr["cum"], numcols=[]))

    out.append(f"<h3>2 最新周单点：{tr['week_label']} 边际动能</h3>")
    out.append("<p class='footnote'>最新周为<b>单周口径</b>，与月度 / 年度累计口径不同，单独列示、不与月报数字相加。</p>")
    out.append(_tbl(["指标（最新周）", "本期值", "对比基准", "备注"], tr["week_only"]))

    out.append("<h3>3 日均节奏：消除天数差异后的提速判断</h3>")
    out.append("<p class='footnote'>周 7 天、10 月全月 31 天、11 月上半月 15 天，天数不同不可直接比绝对额；"
               "折算<b>日均</b>后比较，仅作节奏方向参考。</p>")
    out.append(_tbl(["期间", "我司签单(万)", "天数", "日均(万)", "相对 10 月全月"], tr["pace"], numcols=[1, 3]))

    if tr.get("city"):
        out.append("<h3>4 地市年累计份额迁移（10 月末 → 最新周）</h3>")
        out.append("<p class='footnote'>按份额变化降序排列；正值=份额提升，负值=份额回落。</p>")
        out.append(_tbl(["地市", "10 月末份额", "最新份额", "变化(pp)", "判断"], tr["city"], numcols=[1, 2, 3]))

    out.append("<div class='callout'><span class='tag'>口径说明</span><ul>" +
               "".join(f"<li>{n}</li>" for n in tr.get("notes", [])) + "</ul></div>")
    return out


def _render_v3_chapters(R: dict, cx: dict) -> list:
    """v3.0 新增章节：燃油家用车 / 渠道结构 / 平台运营漏斗 / 分车型明细。
    数据不可用时给出明确提示，不报错。"""
    out = []
    n = [11]  # 前序章节编号到 11，本章从 12 起，16 留给「口径与来源」

    def head(title):
        n[0] += 1
        out.append(f"<h2><span class='no'>{n[0]:02d}</span>{title}</h2>")

    # ---- 燃油家用车 ----
    head("燃油家用车结构（我司 vs 市场）")
    fuel = R.get("fuel", {})
    if fuel.get("available") and fuel.get("rows"):
        rows = []
        for r in fuel["rows"]:
            rows.append([r["期间"], _f(r["我司燃油保费(万)"]),
                         _f(r["我司燃油保费占比%"]) + "%" if r["我司燃油保费占比%"] is not None else "—",
                         _f(r["市场燃油保费占比%"]) + "%" if r["市场燃油保费占比%"] is not None else "—",
                         _f(r["我司燃油保费份额%"]) + "%" if r["我司燃油保费份额%"] is not None else "—",
                         f"<span class='{_cls(r['我司燃油保费同比%'])}'>{_signed(r['我司燃油保费同比%'])}</span>" if r["我司燃油保费同比%"] is not None else "—"])
        out.append(_tbl(["期间", "我司燃油保费(万)", "我司燃油占整体%", "市场燃油占比%", "我司燃油保费份额%", "我司燃油同比"],
                        rows, numcols=[1, 2, 3, 4, 5]))
        last = fuel["rows"][-1]
        if last.get("我司燃油保费占比%") is not None and last.get("市场燃油保费占比%") is not None:
            d = last["我司燃油保费占比%"] - last["市场燃油保费占比%"]
            out.append(f"<p class='footnote'>我司燃油车保费占整体车险 {_f(last['我司燃油保费占比%'])}%，"
                       f"市场为 {_f(last['市场燃油保费占比%'])}%，"
                       f"{'高于' if d >= 0 else '低于'}市场 {abs(d):.2f}pp；"
                       "在新能源切换加速背景下，燃油依赖度偏高是中期结构风险点。</p>")
    else:
        out.append("<p class='footnote'>暂无配套数据：燃油家用车（月版为独立文件，需与承保统计一起选中）。</p>")

    # ---- 渠道结构 ----
    head("渠道结构：我司保费来源分布")
    ch = R.get("channel", {})
    if ch.get("available") and ch.get("me"):
        mech = ch["me"]
        cols = ["传统直销", "新渠道直销", "电话网络直销", "专业代理", "兼业代理", "保险经纪", "其他"]
        items = [(c, mech.get(c), _f(mech.get(c)) + "%" if mech.get(c) is not None else "—") for c in cols]
        out.append(f"<p>我司本期签单保费 <mark>{_f(mech.get('保费(万)'))} 万元</mark>，渠道构成如下（占比%）：</p>")
        out.append(_bars(items))
        valid = [(c, v) for c, v, _ in items if v is not None]
        if valid:
            top = sorted(valid, key=lambda x: -x[1])[:2]
            out.append(f"<p class='footnote'>占比最高的渠道为" + "、".join(f"{c} {v:.1f}%" for c, v in top)
                       + "；代理渠道合计依赖度与直销/电网销占比，是渠道话语权与获客成本的观察重点。</p>")
        if ch.get("rows"):
            prows = []
            for r in ch["rows"]:
                prows.append([r["公司"], _f(r["保费(亿)"])]
                             + [_f(r.get(c)) + "%" if r.get(c) is not None else "—" for c in cols])
            out.append("<h3>主要同业渠道占比对比</h3>")
            out.append(_tbl(["公司", "保费(亿)"] + cols, prows, numcols=list(range(1, 2 + len(cols)))))
    else:
        out.append("<p class='footnote'>暂无配套数据：公司渠道（来自平台运行情况文件）。</p>")

    # ---- 平台运营漏斗 ----
    head("平台运营：询价→确认→签单→续保漏斗")
    pf = R.get("platform", {})
    if pf.get("available") and pf.get("rows"):
        rows = []
        for r in pf["rows"]:
            rows.append([r["险种"], r.get("口径", "全省"),
                         _f(r["询价月"], 0), _f(r["确认月"], 0),
                         _f(r["确认比%"]) + "%" if r["确认比%"] is not None else "—",
                         _f(r["签单件数"], 0), _f(r["续保件数"], 0),
                         _f(r["续保率%"]) + "%" if r["续保率%"] is not None else "—"])
        out.append(_tbl(["险种", "口径", "本月询价量", "本月确认量", "询价→确认率", "签单件数", "续保件数", "续保率"],
                        rows, numcols=[1, 2, 3, 4, 5, 6, 7]))
        out.append("<div class='callout'><span class='tag'>运营视角</span><p>平台数据把「保费结果」往前追溯到"
                   "「询价→确认→签单→续保」的过程漏斗，可用于定位转化率偏低的地市与险种，"
                   "是相比单纯保费分析的过程管理增量。</p></div>")
    else:
        out.append("<p class='footnote'>暂无配套数据：平台运行（询价/确认/签单件数/续保率等）。</p>")

    # ---- 分车型明细 ----
    head("分车型明细：全量 / 新车 × 投保 / 起保")
    ct = R.get("cartype", {})
    if ct.get("available") and ct.get("rows"):
        rows = []
        for r in ct["rows"]:
            rows.append([r["口径"], r["类别"], _f(r["市场保费(亿)"]),
                         _f(r["我司保费(亿)"]),
                         _f(r["我司份额%"]) + "%" if r["我司份额%"] is not None else "—", r["记录数"]])
        out.append(_tbl(["口径", "类别", "市场保费(亿)", "我司保费(亿)", "我司份额%", "明细记录数"],
                        rows, numcols=[2, 3, 4, 5]))
        out.append("<p class='footnote'>分车型数据为明细级（分公司/分地市 × 车辆使用性质 × 车辆种类 × 渠道），"
                   "此处按全量/新车 × 投保/起保汇总展示，完整明细见配套源文件。</p>")
    else:
        out.append("<p class='footnote'>暂无配套数据：分车型（7 卷分卷包需解压成 xlsx 后一起选中）。</p>")
    return out


def render(R: dict) -> str:
    mt = R["market_total"]
    me = R["me_kpi"]
    ne = R["ne"]
    mkt = R["market"]
    city = R["city"]
    cne = R["city_ne"]
    diag = R["diag"]
    iv = R["interval"]
    cx = _ctx(R)
    periods, cur, pdesc = cx["periods"], cx["cur"], cx["pdesc"]
    period_label = cx["label"]
    act = cx["active"]

    out = [
        "<!DOCTYPE html><html lang='zh-CN'><head><meta charset='UTF-8'>",
        "<meta name='viewport' content='width=device-width,initial-scale=1.0'>",
        f"<title>{period_label} 车险承保深度分析报告</title><style>{CSS}</style></head><body><div class='page'>",
        "<header class='cover'><div class='kicker'>车险承保 · 多维度深度分析 · " + cx["ver_label"] + "</div>",
        f"<h1>车险承保深度分析报告<br>{period_label}</h1>",
        f"<p class='sub'>基于车险承保情况统计（签单 / 起保双口径，{' / '.join(periods)} 时间维度），"
        f"聚焦市场格局、我司竞争力、新能源结构、新车定价与地市诊断，"
        f"为经营决策提供可落地的判断依据。</p>",
        "<div class='meta'>"
        f"<span><b>统计主体</b> 河北全省及 12 地市 + 雄安新区</span>"
        f"<span><b>经营主体</b> {R['n_company']} 家财险公司</span>"
        f"<span><b>我司</b> {C.ME_SHORT}</span>"
        f"<span><b>数据口径</b> 签单 / 起保 · {cx['ver_label']}</span>"
        f"<span><b>金额单位</b> 万元</span>"
        f"<span><b>编制</b> {datetime.now().strftime('%Y-%m-%d')}</span>"
        "</div></header>",
    ]

    # v3.1 最新周快报横幅（有周数据时才出现）
    out.append(_render_trend_banner(R))

    # 00 核心结论
    out.append("<h2><span class='no'>00</span>核心结论</h2>")
    catch, nec = R["catchup"], R["ne_catchup"]
    cr_prev = R['cr'].iloc[1]['变动(pp)'] if len(R['cr']) > 1 else None
    ne_gap = ne[cur]['我司新能源占比%'] - ne[cur]['市场新能源占比%'] if (ne[cur]['我司新能源占比%'] is not None and ne[cur]['市场新能源占比%'] is not None) else None
    kpis = [
        (_f(mt[cur]["本期"] / 10000, 2) + " 亿", f"本{cur}签单保费", _signed(mt[cur]["同比%"]) if mt[cur]["同比%"] is not None else ""),
        (_f(mt["年"]["本期"] / 10000, 2) + " 亿", "全省年累计签单", _signed(mt["年"]["同比%"]) if mt["年"]["同比%"] is not None else ""),
        (_f(me[cur]["份额%"]) + "%", f"我司{cur}份额", f"第 {me[cur]['排名']}"),
        (_f(me["年"]["份额%"]) + "%", "我司年份额", f"第 {me['年']['排名']} · {_signed(me['年']['同比%'])}"),
        (_f(R["cr5"]) + "%", "年 CR5", f"较同期 {_signed(cr_prev,2,'pp')}" if cr_prev is not None else ""),
        (_f(ne[cur]["市场新能源占比%"]) + "%", f"市场新能源渗透（{cur}）", "结构性机会"),
        (_f(ne[cur]["我司新能源占比%"]) + "%", f"我司新能源渗透（{cur}）",
         (f"{'高于' if ne_gap >= 0 else '低于'}市场 {abs(ne_gap):.2f}pp" if ne_gap is not None else "")),
        (_f(nec["可增保费(万)"], 0) + " 万", "新能源补齐可增保费", f"年渗透 {_f(nec['缺口pp'])}pp 缺口" if nec["可增保费(万)"] else ""),
    ]
    out.append("<div class='kpi-grid'>")
    for item in kpis:
        v, l = item[0], item[1]
        k = ""
        d = item[2] if len(item) > 2 else ""
        if "同比" in d and d.startswith("-"):
            k = "warn"
        elif "份额" in l or "CR5" in l:
            k = "gold"
        elif "新能源" in l:
            k = "ok"
        out.append(f"<div class='kpi'><div class='v {k}'>{v}</div><div class='l'>{l}</div>"
                   f"<div class='d'>{d}</div></div>")
    out.append("</div>")
    out.append("<div class='callout'><span class='tag'>关键判断 · 由数据规则自动生成，换同格式数据自动重算</span><ul>")
    for h in R["highlights"]:
        out.append(f"<li>{h}</li>")
    out.append("</ul></div>")

    # 01 市场总览
    out.append("<h2><span class='no'>01</span>市场总览：45 家主体竞争格局</h2>")
    out.append(f"<p>全省车险年度累计签单 <mark>{_f(mt['年']['本期'])} 万元</mark>，"
               f"CR5 达 <mark>{_f(R['cr5'])}%</mark>，头部集中。"
               f"人保财险、平安产险、太保财险稳居前三。切换标签查看{' / '.join(periods)}时间维度。</p>")
    out.append("<div class='tabs'>" + "".join(
        f"<div class='tab{' active' if i == act else ''}' data-t='mkt-{p}'>{p}签单</div>"
        for i, p in enumerate(periods)) + "</div>")
    for i, p in enumerate(periods):
        rows, mf = [], []
        for _, r in mkt.iterrows():
            rows.append([str(r["公司"]), _f(r[f"{p}保费(万)"]),
                         f"<span class='{_cls(r[f'{p}同比%'])}'>{_signed(r[f'{p}同比%'])}</span>",
                         _f(r[f"{p}份额%"]) + "%", str(r[f"{p}排名"])])
            mf.append(r["公司"] == C.ME_SHORT)
        out.append(f"<div class='panel{' active' if i == act else ''}' id='mkt-{p}'>" +
                   _tbl(["公司", f"{p}签单保费(万)", "同比", "份额", "排名"], rows, me_flags=mf, numcols=[1, 2, 3]) +
                   "</div>")
    bars = [(str(r["公司"]), r["年保费(万)"], _f(r["年份额%"]) + "%")
            for _, r in mkt.head(10).iterrows()]
    out.append("<h3>年签单 TOP10 份额分布（我司金色高亮）</h3>")
    out.append(_bars(bars, me_key=C.ME_SHORT, fmt=lambda v: _f(v) + "%"))

    # 02 我司定位
    out.append("<h2><span class='no'>02</span>我司定位：份额、排名与同比</h2>")
    vs = []
    for p in periods:
        vs.append([pdesc.get(p, p), _f(me[p]["保费(万)"]), _f(me[p]["份额%"]) + "%",
                   f"第 {me[p]['排名']}", f"<span class='{_cls(me[p]['同比%'])}'>{_signed(me[p]['同比%'])}</span>"])
    out.append(_tbl(["期间", "我司保费(万)", "份额", "市场排名", "同比"], vs, numcols=[1, 2, 4]))
    trend_note = (f"{cur}表现强于年度累计，说明近期份额有所抬升" if (me[cur]['份额%'] or 0) > (me['年']['份额%'] or 0)
                  else f"{cur}份额低于年度累计，近期承压")
    out.append("<div class='callout'><span class='tag'>定位速览</span><p>"
               + "、".join(f"{p}份额 <b>{_f(me[p]['份额%'])}%</b>（第 {me[p]['排名']}）" for p in periods)
               + f"。{trend_note}；年累计同比仍为负，需关注全年走势。</p></div>")

    # 03 地市竞争
    out.append("<h2><span class='no'>03</span>地市竞争：12 地市 + 雄安新区</h2>")
    out.append("<p>各地市以本地合计行为统一分母计算我司份额与排名。切换标签查看各口径。</p>")
    out.append("<div class='tabs'>" + "".join(
        f"<div class='tab{' active' if i == act else ''}' data-t='city-{p}'>{p}口径</div>"
        for i, p in enumerate(periods)) + "</div>")
    for i, p in enumerate(periods):
        rows = []
        for _, r in city.iterrows():
            share = r[f"份额_{p}"]
            rows.append([str(r["地市"]), _f(r[f"大盘_{p}"]), _f(r[f"我司_{p}"]),
                         _f(share) + "%", f"第 {r[f'排名_{p}']}",
                         f"<span class='{_cls(r[f'同比_{p}'])}'>{_signed(r[f'同比_{p}'])}</span>"])
        out.append(f"<div class='panel{' active' if i == act else ''}' id='city-{p}'>" +
                   _tbl(["地市", "大盘保费(万)", "我司保费(万)", "我司份额", "我司排名", "我司同比"], rows,
                        numcols=[1, 2, 3, 5]) + "</div>")
    cbar = [(str(r["地市"]), r["份额_年"], _f(r["份额_年"]) + "%") for _, r in city.iterrows()]
    out.append("<h3>年累计我司份额（地市对比）</h3>")
    out.append(_bars(cbar))
    out.append("<p class='footnote'>注：排名为公司在本地市的保费排名（不含合计行）。</p>")

    # 04 新能源专题
    out.append("<h2><span class='no'>04</span>新能源专题：结构性增长引擎</h2>")
    out.append("<p>市场新能源保费同比保持高增长，而传统非新能源普遍负增长——"
               f"新能源是车险市场当下最确定的结构性机会。以下为{' / '.join(periods)}的市场与我司渗透率。</p>")
    rows = []
    for p in periods:
        n = ne[p]
        rows.append([pdesc.get(p, p),
                     _f(n["市场新能源(万)"]), _f(n["市场非新能源(万)"]),
                     _f(n["市场新能源占比%"]) + "%",
                     _f(n["我司新能源占比%"]) + "%",
                     f"<span class='{_cls(n['市场新能源同比%'])}'>{_signed(n['市场新能源同比%'],1)}</span>",
                     f"<span class='{_cls(n['市场非新能源同比%'])}'>{_signed(n['市场非新能源同比%'],1)}</span>"])
    out.append(_tbl(["期间", "市场新能源(万)", "市场非新能源(万)", "市场NE占比", "我司NE占比", "NE同比", "非NE同比"],
                    rows, numcols=[1, 2, 3, 4, 5, 6]))
    # 板块 × 能源
    out.append(f"<h3>5 车型板块 × 新能源/非新能源（本{cur}，全省合计）</h3>")
    seg = R["seg"]
    srows = []
    for _, r in seg.iterrows():
        srows.append([r["能源"], r["板块"], _f(r["本期保费(万)"]),
                      f"<span class='{_cls(r['同比%'])}'>{_signed(r['同比%'])}</span>"])
    out.append(_tbl(["能源", "车型板块", "本期保费(万)", "同比"], srows, numcols=[2, 3]))
    seg = R["seg"]
    fast = seg[(seg["能源"] == "新能源") & (seg["同比%"].notna())].nlargest(3, "同比%")
    fast_txt = "、".join(f"{r['板块']} {r['同比%']:+.1f}%" for _, r in fast.iterrows())
    out.append("<div class='callout'><span class='tag'>核心洞察</span><p>"
               f"货车板块新能源同比增速居前（{fast_txt}），"
               "而对应非新能源板块多为负增长——新能源正快速渗透营运货车场景，"
               "这是超越传统家用车赛道的关键增量。</p></div>")
    # 地市新能源占比
    out.append("<h3>各地市新能源渗透率排名（年累计）</h3>")
    cne_rows = []
    for _, r in cne.iterrows():
        cne_rows.append([str(r["地市"]), _f(r["新能源保费_年"]), _f(r["新能源占比_年"]) + "%",
                         str(r["排名_年"])])
    out.append(_tbl(["地市", "新能源保费(万)", "新能源占比", "排名"], cne_rows, numcols=[1, 2]))
    out.append(_bars([(str(r["地市"]), r["新能源占比_年"], _f(r["新能源占比_年"]) + "%")
                      for _, r in cne.iterrows()]))
    # 公司新能源排名
    out.append("<h3>45 家主体新能源保费排名（年累计 TOP15）</h3>")
    cn_rows = []
    for _, r in R["comp_ne"].head(15).iterrows():
        cn_rows.append([str(r["排名"]), str(r["公司"]), _f(r["新能源保费(万)"]),
                        _f(r["新能源占比%"]) + "%"])
    out.append(_tbl(["排名", "公司", "新能源保费(万)", "公司NE占比"], cn_rows, numcols=[2, 3]))

    # 05 新车定价系数（周/月/年三口径）
    out.append("<h2><span class='no'>05</span>新车 / 自主定价系数</h2>")
    out.append("<p>系数越高=相对基准承保价越贵（定价更充分/承保更审慎）。"
               "<b>折扣率与定价系数方向相反，二者只并列、不叠加解读</b>。切换标签查看各口径。</p>")
    pr = R["price"]
    out.append("<div class='tabs'>" + "".join(
        f"<div class='tab{' active' if i == 0 else ''}' data-t='price-{p}'>{p}口径</div>"
        for i, p in enumerate(periods)) + "</div>")
    for i, p in enumerate(periods):
        sub = pr[pr["期间"] == p]
        prows = []
        for _, r in sub.iterrows():
            prows.append([r["能源"], r["车型"], _f(r["市场定价系数"], 4), _f(r["我司定价系数"], 4),
                          f"<span class='{_cls(r['差异'], reverse=True)}'>{_signed(r['差异'], 4, '')}</span>"])
        out.append(f"<div class='panel{' active' if i == 0 else ''}' id='price-{p}'>" +
                   _tbl(["能源", "车型细分", "市场定价系数", "我司定价系数", "差异(我司-市场)"], prows,
                        numcols=[2, 3, 4]) + "</div>")
    out.append("<p class='footnote'>注：系数为 0 或异常值（如 0.0000）表示该细分我司当期无有效业务或数据缺失，解读时剔除。</p>")

    # 06 家用车结构
    out.append("<h2><span class='no'>06</span>家用车承保结构：交强 vs 商业</h2>")
    hs = R["house"]
    hrows = []
    for _, r in hs.iterrows():
        hrows.append([r["期间"], r["口径"], _f(r["交强险(万)"]), _f(r["商业险(万)"]),
                      _f(r["交强险占比%"]) + "%"])
    out.append(_tbl(["期间", "口径", "交强险(万)", "商业险(万)", "交强险占比"], hrows, numcols=[2, 3, 4]))
    ne_hs = hs[(hs["期间"] == pdesc.get(cur, cur)) & (hs["口径"] == "新能源")]
    nne_hs = hs[(hs["期间"] == pdesc.get(cur, cur)) & (hs["口径"] == "非新能源")]
    ne_pct = ne_hs["交强险占比%"].iloc[0] if len(ne_hs) else None
    nne_pct = nne_hs["交强险占比%"].iloc[0] if len(nne_hs) else None
    hpct = (f"新能源家用车交强险占比约 {_f(ne_pct)}% vs 非新能源 {_f(nne_pct)}%，"
            if ne_pct is not None and nne_pct is not None else "")
    out.append(f"<p class='footnote'>{hpct}"
               "新能源商业险保费占比更高，反映新能源家用车商业险保额/保费结构更重。</p>")

    # 07 起保口径
    out.append("<h2><span class='no'>07</span>起保口径交叉验证</h2>")
    out.append("<p>签单按投保确认时间、起保按生效时间统计。两者差额反映签单到生效的时滞与批改退保；"
               "同比之差反映业务实质下滑与签单显示的偏离。</p>")
    qb = R["qb"]
    qrows = []
    for _, r in qb.iterrows():
        diff = (r["签单保费(万)"] - r["起保保费(万)"]) if (r["签单保费(万)"] is not None and r["起保保费(万)"] is not None) else None
        qrows.append([r["期间"], _f(r["签单保费(万)"]), _f(r["起保保费(万)"]),
                      _f(diff),
                      f"<span class='{_cls(r['起保同比%'])}'>{_signed(r['起保同比%'])}</span>",
                      _f(r["我司起保(万)"]), _f(r["我司起保份额%"]) + "%"])
    out.append(_tbl(["期间", "签单保费(万)", "起保保费(万)", "签单−起保(万)", "起保同比", "我司起保(万)", "我司起保份额"],
                    qrows, numcols=[1, 2, 3, 4, 5, 6]))
    qb_year = qb[qb["期间"].str.contains("年度")].iloc[0] if qb["期间"].str.contains("年度").any() else None
    if qb_year is not None and mt["年"]["同比%"] is not None and qb_year["起保同比%"] is not None:
        gap = qb_year["起保同比%"] - mt["年"]["同比%"]
        out.append("<div class='callout'><span class='tag'>双口径解读</span><p>"
                   f"年度签单同比 <b>{_signed(mt['年']['同比%'])}</b>、起保同比 <b>{_signed(qb_year['起保同比%'])}</b>，"
                   f"相差 <b>{gap:+.2f}pp</b>——起保口径好于签单，说明业务实质下滑小于签单显示，"
                   "建议周度看板固定并列两口径并对差额异常地市单独预警。</p></div>")

    # 08 强弱诊断（份额水平 × 同比趋势 二维判断）
    out.append("<h2><span class='no'>08</span>强弱诊断：份额水平 × 同比趋势</h2>")
    out.append("<p>以我司全省份额为基准，叠加各地市<b>我司年累计同比</b>做二维判断。关键修：<b>高份额不等于健康</b>——"
               "份额高但两位数据下滑，是\"正在被侵蚀\"而非\"巩固优势\"，需优先止血。</p>")
    drows = []
    for _, r in diag.iterrows():
        gap, yoy = r["份额差(pp)"], r["我司同比%"]
        badge = str(r["诊断"])
        yoy_s = f"<span class='{_cls(yoy)}'>{_signed(yoy)}</span>"
        # 诊断徽章：失速/攻坚=红，巩固/向好=绿，其余中性
        if "失速" in badge:
            bcls = "warn"
        elif "巩固" in badge or "向好" in badge or "改善" in badge:
            bcls = "ok"
        else:
            bcls = "warn" if ("洼地" in badge or "落后" in badge) else ""
        tag = f"<span class='badge {bcls}'>" + badge + "</span>" if bcls else badge
        drows.append([str(r["地市"]), _f(r["大盘(万)"]), _f(r["我司保费(万)"]),
                      _f(r["我司份额%"]) + "%",
                      f"<span class='{_cls(gap)}'>{_signed(gap, 2, 'pp')}</span>",
                      yoy_s, str(r["趋势"]),
                      str(r["排名"]) if r["排名"] is not None else "—",
                      _f(r["新能源占比%"]) + "%", tag])
    out.append(_tbl(["地市", "大盘(万)", "我司保费(万)", "我司份额", "份额差", "我司同比", "趋势", "排名", "NE占比", "诊断"],
                    drows, numcols=[1, 2, 3, 4, 5, 8]))
    # 异动预警（对应 OfficeAce 指出的缺失）
    alerts = R.get("alerts", [])
    if alerts:
        ali = "".join(
            f"<li><b>{a['地市']}</b>：我司年累计同比 <b class='neg'>{a['我司同比%']:+.2f}%</b>，"
            f"份额 {a['份额%']:.2f}%（{a['份额差(pp)']:+.2f}pp）——{a['研判']}。</li>" for a in alerts)
        out.append("<div class='callout' style='border-left-color:var(--danger)'><span class='tag' style='color:var(--danger)'>异动预警 · 我司同比跌幅前三</span><ul>"
                   + ali + "</ul></div>")
    # 行动建议派工单（P0/P1/P2）
    out.append("<h3>行动派工单 · 按优先级</h3>")
    out.append("<p class='footnote'>每条含「问题—数字—动作—目标—时限」，可直接分解派工。换一份同格式数据会自动重算主体与数值。</p>")
    for a in R.get("actions", []):
        p = a["级别"]
        out.append(f"<div class='action {p.lower()}'>"
                   f"<div class='ah'><span class='pri {p.lower()}'>{p}</span><span class='at'>{a['主题']}</span></div>"
                   f"<div class='kv'><b>问题</b>{a['问题']}</div>"
                   f"<div class='kv'><b>数字</b>{a['数字']}</div>"
                   f"<div class='kv'><b>动作</b>{a['动作']}</div>"
                   f"<div class='grid'><div><span class='kv'><b>目标</b>{a['目标']}</span></div>"
                   f"<div><span class='kv'><b>时限</b>{a['时限']}</span></div></div>"
                   f"</div>")

    # 09 金额化缺口专题
    out.append("<h2><span class='no'>09</span>缺口金额化：把百分比翻译成钱</h2>")
    gs, ca, nec2 = R["gap_summary"], R["catchup"], R["ne_catchup"]
    sg0 = R.get("sign_gap", {})
    src_note = sg0.get("来源", "签单口径表")
    sign_lead = (f"全口径签单同比净减约 <b>{_f(abs(sg0['净减(万)']),0)} 万元</b>"
                 f"（来源：{src_note}）；"
                 if sg0.get("净减(万)") is not None else "")
    out.append("<div class='callout'><span class='tag'>一句话</span><p>"
               + sign_lead
               + f"分板块口径净少做约 <b>{_f(abs(gs['净缺口(万)']),0)} 万元</b>"
                 f"（来源：分板块统计表，仅覆盖 5 类车型、非全口径）；"
               f"要追平市场增速，剩余 {ca['剩余周数']} 周需新增约 <b>{_f(ca['追平需新增(万)'],0)} 万元</b>"
               f"（周均 {_f(ca['周均需增(万)'],0)} 万，约为本{cur}保费的 {_f(ca['占当前周保费%'],1)}%）；"
               f"若年新能源渗透率补至市场水平，可增约 <b>{_f(nec2['可增保费(万)'],0)} 万元</b>。</p></div>")
    out.append("<h3>板块缺口量化（我司 · 年累计，按缺口升序）</h3>")
    src_hint = ("缺口 = 本期 − 同期；分板块表「同期」直接读取源表同期列，可逐格追溯到单元格。"
                if cx["version"] == "weekly" else
                "缺口 = 本期 − 同期；月版分板块表保留同期列、可逐格追溯；但签单全口径表无同期列，其缺口为同比反推值（见上）。")
    out.append(f"<p class='footnote'>{src_hint}负值=失血，正值=增量。"
               "注意本表来自「分板块统计」sheet，覆盖范围小于签单全口径，故净额与上句签单净减数不同、不可直接比较。</p>")
    sg = R["seg_gap"]
    sgrows = []
    for _, r in sg.iterrows():
        g = r["缺口(万)"]
        sgrows.append([r["能源"], r["板块"], _f(r["我司本期(万)"]), _f(r["同期(万)"]),
                       f"<span class='{_cls(g)}'>{_f(g)}</span>",
                       f"<span class='{_cls(r['我司同比%'])}'>{_signed(r['我司同比%'])}</span>",
                       f"<span class='{_cls(r['市场同比%'])}'>{_signed(r['市场同比%'])}</span>",
                       f"<span class='{_cls(r['跑输市场(pp)'])}'>{_signed(r['跑输市场(pp)'],2,'pp')}</span>"])
    out.append(_tbl(["能源", "车型板块", "我司本期(万)", "同期(万)", "缺口(万)", "我司同比", "市场同比", "跑输市场"],
                    sgrows, numcols=[2, 3, 4, 5, 6, 7]))
    out.append(f"<p>失血合计 <b class='neg'>{_f(gs['失血合计(万)'],0)} 万</b>、"
               f"其余板块对冲 <b class='pos'>+{_f(gs['对冲增量(万)'],0)} 万</b>——"
               f"失血最大的两个板块为 "
               + "、".join(f"{r['能源']}{r['板块']}（{_f(r['缺口(万)'],0)}万）" for _, r in sg.head(2).iterrows())
               + "。</p>")
    # 份额洼地金额化
    out.append("<h3>份额洼地 · 每提升 0.5pp 的金额含义</h3>")
    shg = R["share_gap"]
    if len(shg):
        shrows = []
        for _, r in shg.head(5).iterrows():
            shrows.append([r["地市"], _f(r["大盘(万)"]), _f(r["我司份额%"]) + "%",
                           f"<span class='neg'>{_signed(r['份额差(pp)'],2,'pp')}</span>",
                           f"≈ {_f(r['每+0.5pp≈(万)'],0)} 万"])
        out.append(_tbl(["地市", "大盘(万)", "我司份额", "份额差", "每+0.5pp 可增"], shrows, numcols=[1, 2, 3, 4]))

    # 10 四视角对标
    out.append("<h2><span class='no'>10</span>四视角对标：象限 · 集中度 · 同业 · 份额</h2>")
    # 四象限
    out.append("<h3>10.1 四象限（份额变动方向 × 增速）</h3>")
    out.append("<p class='footnote'>以市场年同比为增速分界、份额变动方向为份额分界。份额变动=本期份额−同期份额（各自按同期保费重算）。</p>")
    qc = R["quad_count"]
    me_yoy = me["年"]["同比%"]
    out.append(f"<p>当前分布：<b>双高 {qc.get('双高（份额升·跑赢）',0)} 家</b>、"
               f"双低 {qc.get('双低（份额降·跑输）',0)} 家；"
               f"「份额升但跑输」{qc.get('份额升但跑输',0)} 家、「份额降但跑赢」{qc.get('份额降但跑赢',0)} 家。"
               f"我司（{C.ME_SHORT}）年同比 {_signed(me_yoy)}，份额变动见下。</p>")
    qdf = R["quadrant"]
    qrows = []
    for _, r in qdf.head(12).iterrows():
        q = r["象限"]
        qcls = "g" if "双高" in q else ("r" if "双低" in q else "")
        qrows.append([r["排名"], r["公司"] + ("★" if r["公司"] == C.ME_SHORT else ""),
                      _f(r["年保费(万)"]), _f(r["年份额%"]) + "%",
                      f"<span class='{_cls(r['份额变动(pp)'])}'>{_signed(r['份额变动(pp)'],3,'pp')}</span>",
                      f"<span class='{_cls(r['年同比%'])}'>{_signed(r['年同比%'])}</span>",
                      f"<span class='quad {qcls}'>{q}</span>"])
    out.append(_tbl(["排名", "公司", "年保费(万)", "年份额", "份额变动", "年同比", "象限"], qrows,
                    numcols=[2, 3, 4, 5], me_flags=[("★" in str(row[1])) for row in qrows]))
    out.append("<p class='footnote'>表中为 TOP12，完整 45 家见配套 Excel。并列变动为 0 的公司归入上升侧。</p>")
    # 集中度
    out.append("<h3>10.2 市场集中度 CR3 / CR5 / CR10（本期 vs 同期，各自重排）</h3>")
    crrows = []
    for _, r in R["cr"].iterrows():
        crrows.append([r["指标"], _f(r["本期%"]) + "%", _f(r["同期%"]) + "%",
                       f"<span class='{_cls(r['变动(pp)'])}'>{_signed(r['变动(pp)'],2,'pp')}</span>"])
    out.append(_tbl(["指标", "本期", "同期", "变动"], crrows, numcols=[1, 2, 3]))
    # 同业对标
    out.append("<h3>10.3 我司 vs 主要同业（年口径）</h3>")
    prow2 = []
    for _, r in R["peer"].iterrows():
        prow2.append([r["主体"], _f(r["年保费(亿)"]), _f(r["年份额%"]) + "%",
                      f"<span class='{_cls(r['年同比%'])}'>{_signed(r['年同比%'])}</span>",
                      _f(r["当期份额%"]) + "%", _f(r["新能源渗透%"]) + "%" if r["新能源渗透%"] is not None else "—",
                      _f(r["年定价系数"], 4) if r["年定价系数"] is not None else "—"])
    out.append(_tbl(["主体", "年保费(亿)", "年份额", "年同比", f"{cur}份额", "新能源渗透", "年定价系数"],
                    prow2, numcols=[1, 2, 3, 4, 6], me_flags=[("★" in str(row[0])) for row in prow2]))

    # 11 计算自检
    out.append("<h2><span class='no'>11</span>计算自检</h2>")
    out.append("<p class='footnote'>以下校验由程序在生成时逐项执行；换一份同格式数据会重新校验主体、数值与结论方向。</p>")
    ckrows = []
    for c in R["checks"]:
        cls = "check-ok" if c["结果"] == "通过" else "check-warn"
        ckrows.append([c["项目"], f"<span class='{cls}'>{c['结果']}</span>", c["实测值"]])
    out.append(_tbl(["检查项", "结果", "实测值"], ckrows))

    # ============ v3.0 新增章节：平台运营 / 渠道结构 / 分车型 / 燃油家用车 ============
    out.extend(_render_v3_chapters(R, cx))

    # ============ v3.1 新增章节：最新周 × 上月月报 跨期趋势 ============
    out.extend(_render_trend_chapter(R))

    # 口径与来源
    _src_no = "17" if (R.get("trend") or {}).get("available") else "16"
    out.append(f"<h2><span class='no'>{_src_no}</span>口径与来源</h2>")
    src_label = "月度版（含周）" if cx["version"] == "monthly" else "周版"
    gap_note = ("签单全口径表无同期列，全口径净减用同比反推（已标注）；分板块表保留同期列、可逐格追溯。"
                if cx["version"] == "monthly" else
                "签单全口径与分板块表的同期列均直接读取源表，可逐格追溯；起保口径因源表无同期列才用同比反推。")
    out.append("<ul>"
               f"<li><b>数据源</b>：{R['source'].split('/')[-1]}（{src_label}）；核心统计含说明、统计区间、签单口径、起保口径、分板块统计等工作表。"
               + ("另自动关联「平台运行情况」「燃油家用车」「分车型」配套文件。" if cx["version"] == "monthly" else "") + "</li>"
               "<li><b>份额</b> = 我司保费 ÷ 同地市同口径合计行保费；合计行（zz合计）只作分母，不参与公司排名。</li>"
               "<li><b>同比</b>取源报表披露值（(本期−同期)/同期），比率为百分数数值；金额单位为万元。</li>"
               f"<li><b>缺口口径</b>：{gap_note}三个缺口数字来自不同表、不可相加。</li>"
               "<li><b>新能源口径</b>：市场/我司渗透率 = 新能源保费 ÷（新能源+非新能源），分板块覆盖 5 类车型；"
               "家用车结构渗透率仅含家用车险，两者口径不同不可直接比较。</li>"
               "<li><b>排名</b>按保费降序、并列取最小名次；零/负保费主体参与排名。</li>"
               "<li><b>数据提示</b>：定价系数中个别细分为 0 表示当期无有效业务，解读时剔除。</li>"
               f"<li>由「车险承保分析器·{src_label} v{C.VERSION}」本地生成于 {datetime.now().strftime('%Y-%m-%d %H:%M')}，全程离线，数据不离开本机。</li>"
               "</ul>")
    out.append("<footer>车险承保分析器 · " + src_label + " v" + C.VERSION + " · " + period_label +
               " · 本报告由本地程序自动生成，所有指标统一口径计算并交叉校验。</footer>")

    # tabs JS
    out.append("""<script>
document.querySelectorAll('.tab').forEach(function(t){t.addEventListener('click',function(){
  var wrap=t.closest('h2'); var group=t.getAttribute('data-t').split('-')[0];
  document.querySelectorAll('.tab').forEach(function(x){if(x.getAttribute('data-t').indexOf(group+'-')===0)x.classList.remove('active')});
  document.querySelectorAll('.panel').forEach(function(x){if(x.id.indexOf(group+'-')===0)x.classList.remove('active')});
  t.classList.add('active'); var el=document.getElementById(t.getAttribute('data-t')); if(el)el.classList.add('active');
});});
</script>""")
    out.append("</div></body></html>")
    return "".join(out)


# ============================================================================
# 手机端专用：多标签切换报告（移动优先 / 底部固定 Tab / 首页总结与建议）
# ============================================================================
MOBILE_CSS = r"""
:root{--bg:#FBFAF7;--bg2:#F2F0EA;--ink:#1B1B1B;--muted:#6E6A62;--rule:#DAD6CC;
--accent:#1F3864;--accent2:#B8860B;--danger:#A63D2F;--ok:#1E7A4C;--line:#33558C}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html{scroll-behavior:smooth}
body{margin:0;background:var(--bg);color:var(--ink);font-size:14px;line-height:1.65;
font-family:"PingFang SC","Microsoft YaHei","Source Han Sans SC",Arial,sans-serif;
padding-bottom:calc(64px + env(safe-area-inset-bottom))}
.m-top{position:sticky;top:0;z-index:20;background:var(--accent);color:#fff;
padding:calc(9px + env(safe-area-inset-top)) 14px 10px;box-shadow:0 2px 8px rgba(0,0,0,.16)}
.m-top .t{font-size:15px;font-weight:700;letter-spacing:.02em}
.m-top .s{font-size:11px;opacity:.82;margin-top:2px}
.m-wrap{padding:12px 12px 22px}
.m-panel{display:none}.m-panel.active{display:block}
.tabbar{position:fixed;bottom:0;left:0;right:0;z-index:30;display:flex;background:#fff;
border-top:1px solid var(--rule);padding-bottom:env(safe-area-inset-bottom);
box-shadow:0 -2px 12px rgba(0,0,0,.07)}
.tabbar .tb{flex:1;min-width:0;border:0;background:none;font-family:inherit;cursor:pointer;
padding:8px 1px 7px;color:var(--muted);font-size:11px;display:flex;flex-direction:column;
align-items:center;gap:3px}
.tabbar .tb .ic{width:25px;height:25px;border-radius:7px;background:var(--bg2);
color:var(--muted);display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:700}
.tabbar .tb.on{color:var(--accent);font-weight:700}
.tabbar .tb.on .ic{background:var(--accent);color:#fff}
.card{background:#fff;border:1px solid var(--rule);padding:13px 13px;margin:11px 0;border-radius:2px}
.card>.h{font-size:14px;font-weight:700;color:var(--accent);margin:0 0 10px;
padding-left:9px;border-left:3px solid var(--accent2)}
.subh{font-size:12px;font-weight:700;color:var(--ink);margin:15px 0 7px}
.note{font-size:11px;color:var(--muted);line-height:1.6;margin:6px 0}
.kpis{display:grid;grid-template-columns:repeat(2,1fr);gap:8px;margin:10px 0}
.kpi{background:#fff;border:1px solid var(--rule);border-left:3px solid var(--accent);
padding:9px 10px;min-width:0}
.kpi .v{font-size:19px;font-weight:700;color:var(--accent);line-height:1.2;
white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.kpi .v.warn{color:var(--danger)}.kpi .v.gold{color:var(--accent2)}.kpi .v.ok{color:var(--ok)}
.kpi .l{font-size:11px;color:var(--muted);margin-top:3px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.kpi .d{font-size:10px;color:var(--muted);margin-top:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.sum{background:linear-gradient(135deg,#1F3864,#2E4E84);color:#fff;border-radius:3px;
padding:14px 13px;margin:10px 0;box-shadow:0 3px 12px rgba(31,56,100,.2)}
.sum .st{font-size:10px;letter-spacing:.14em;opacity:.8;margin-bottom:8px}
.sum .lead{font-size:13px;line-height:1.7;margin-bottom:11px}
.sum .lead b{color:#FFD980}
.sum .row{display:flex;gap:8px;margin:7px 0;align-items:flex-start}
.sum .n{flex:none;width:18px;height:18px;border-radius:50%;background:#FFD980;color:#1F3864;
font-size:11px;font-weight:700;display:flex;align-items:center;justify-content:center;margin-top:2px}
.sum .row .tx{font-size:12px;line-height:1.55}
.sum .row .tx b{color:#FFD980}
.sum .acts{border-top:1px solid rgba(255,255,255,.22);margin-top:11px;padding-top:9px}
.sum .acts .at{font-size:11px;opacity:.82;margin-bottom:6px;letter-spacing:.08em}
.sum .acts .ai{font-size:12px;line-height:1.5;margin:5px 0;padding-left:9px;border-left:2px solid #FFD980}
.table-wrap{overflow-x:auto;margin:10px -2px;border:1px solid var(--rule);background:#fff;
max-height:none;-webkit-overflow-scrolling:touch}
.table-wrap table{font-size:12px;min-width:100%;width:auto;border-collapse:collapse}
.table-wrap thead th{background:var(--accent);color:#fff;padding:7px 9px;font-size:11px;
position:static;white-space:nowrap;text-align:left}
.table-wrap tbody td{padding:6px 9px;font-size:12px;white-space:nowrap;border-bottom:1px solid #EEE}
.table-wrap tbody td:first-child,.table-wrap thead th:first-child{position:sticky;left:0;z-index:2;background:#fff}
.table-wrap thead th:first-child{background:var(--accent);color:#fff}
.table-wrap td.num,.table-wrap th.num{text-align:right;font-variant-numeric:tabular-nums}
.table-wrap tr.me td{background:#FBF4E0!important;font-weight:700}
.table-wrap tr.total td{background:var(--bg2);font-weight:700}
.bars{margin:12px 0;background:#fff;border:1px solid var(--rule);padding:12px}
.bar-row{display:grid;grid-template-columns:78px 1fr 60px;gap:7px;font-size:11px;margin:7px 0;align-items:center}
.bar-row>span:first-child{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.bar-row .val{text-align:right;font-variant-numeric:tabular-nums;color:var(--muted)}
.bar-track{height:15px;background:var(--bg2);border-radius:3px;overflow:hidden}
.bar-fill{height:100%;background:var(--line);border-radius:3px}
.bar-row.me .bar-fill,.bar-row.me .bar-track{background:var(--accent2)}
.subtabs{display:flex;gap:6px;margin:10px 0 6px;overflow-x:auto;padding-bottom:3px;-webkit-overflow-scrolling:touch}
.subtab{flex:none;border:1px solid var(--rule);background:#fff;color:var(--muted);
padding:5px 13px;border-radius:14px;font-size:12px;font-weight:600;cursor:pointer}
.subtab.on{background:var(--accent);border-color:var(--accent);color:#fff}
.subpanel{display:none}.subpanel.on{display:block}
.act{border:1px solid var(--rule);border-left:4px solid var(--line);background:#fff;padding:11px 12px;margin:9px 0}
.act.p0{border-left-color:var(--danger)}.act.p1{border-left-color:var(--accent2)}.act.p2{border-left-color:var(--line)}
.act .ah{display:flex;align-items:center;gap:8px;margin-bottom:6px}
.act .at{font-weight:700;color:var(--accent);font-size:13px}
.pri{display:inline-block;padding:1px 7px;border-radius:3px;font-size:10px;font-weight:700;color:#fff;white-space:nowrap}
.pri.p0{background:var(--danger)}.pri.p1{background:var(--accent2)}.pri.p2{background:var(--line)}
.act .kv{font-size:11.5px;margin:3px 0;line-height:1.5}
.act .kv b{color:var(--accent);display:inline-block;min-width:32px}
.act .grid{display:grid;grid-template-columns:1fr 1fr;gap:2px 8px;margin-top:5px}
.badge{display:inline-block;padding:1px 7px;border-radius:9px;font-size:10.5px;font-weight:700}
.badge.warn{background:#F7E6E2;color:var(--danger)}.badge.ok{background:#E4F2EA;color:var(--ok)}
.quad{display:inline-block;padding:1px 7px;border-radius:9px;font-size:10.5px;font-weight:700;white-space:nowrap}
.quad.g{background:#E4F2EA;color:var(--ok)}.quad.r{background:#F7E6E2;color:var(--danger)}
.callout{border-left:3px solid var(--accent2);background:var(--bg2);padding:11px 13px;margin:11px 0;font-size:12.5px;line-height:1.65}
.callout .tag{display:block;font-size:10px;letter-spacing:.08em;color:var(--accent2);font-weight:700;margin-bottom:5px}
.check-ok{color:var(--ok);font-weight:700}.check-warn{color:var(--danger);font-weight:700}
.pos{color:var(--ok)}.neg{color:var(--danger)}
mark{background:none;color:var(--accent2);font-weight:700}
ul,ol{padding-left:1.2rem;margin:6px 0}li{margin-bottom:5px}
.m-foot{text-align:center;color:var(--muted);font-size:10.5px;padding:16px 8px 6px;line-height:1.7}
@media print{body{padding:0}.tabbar,.m-top{display:none}.m-panel{display:block!important;page-break-after:always}.m-wrap{padding:0}}
"""


def _render_trend_mobile(R: dict) -> list:
    """手机版 v3.1 趋势面板：最新周快报 + 年累计两时点 + 单周 + 节奏 + 地市。"""
    tr = R.get("trend") or {}
    if not tr.get("available"):
        return ["<p class='note'>暂无最新周数据：本次仅提供月度（含周）报表，未叠加最新周统计。"
                "上传月报主表时一并选中最新周统计表，即可生成跨期趋势对比。</p>"]
    out = []
    judge_cls = "ok" if tr.get("tag_cls") == "ok" else "warn"
    kp = "".join(
        f"<div class='kpi'><div class='v gold'>{v}</div><div class='l'>{l}</div><div class='d'>{d}</div></div>"
        for v, l, d in tr.get("kpis", []))
    out.append(f"<div class='card'><div class='h'>最新周快报 · {tr['week_label']}</div>"
               f"<p><span class='badge {judge_cls}'>{tr.get('tag', '')}</span> "
               f"对比基准：{tr['month_label']}月报（年累计截至 {tr['month_asof']}）</p>"
               f"<div class='kpis'>{kp}</div>"
               f"<p class='note'>{tr.get('verdict', '')}</p></div>")
    out.append("<div class='subh'>年累计口径：两个时点的指标演进</div>")
    out.append("<p class='note'>份额/同比/排名/渗透率为时点无关指标可直接比较；累计保险费差额主要是时点推进，不代表增速。</p>")
    out.append(_tbl(["指标（年累计）", tr["month_label"] + "月末", "最新", "变化", "判读"], tr["cum"]))
    out.append(f"<div class='subh'>最新周单点（{tr['week_label']}）</div>")
    out.append(_tbl(["指标", "本期", "对比基准", "备注"], tr["week_only"]))
    out.append("<div class='subh'>日均节奏（消除天数差异）</div>")
    out.append(_tbl(["期间", "我司签单(万)", "天数", "日均(万)", "相对10月"], tr["pace"]))
    if tr.get("city"):
        out.append("<div class='subh'>地市年累计份额迁移</div>")
        out.append(_tbl(["地市", "10月末", "最新", "变化(pp)", "判断"], tr["city"]))
    out.append("<div class='subh'>口径说明</div><ul>" +
               "".join(f"<li>{n}</li>" for n in tr.get("notes", [])) + "</ul>")
    return out


def _render_v3_mobile(R: dict, cx: dict) -> list:
    """手机版 v3.0 配套章节（与桌面版 12 章同源，采用手机版 CSS 类）。"""
    out = []

    def subh(t):
        out.append(f"<div class='subh'>{t}</div>")

    def note(t):
        out.append(f"<p class='note'>{t}</p>")

    no_data = lambda why: note("暂无配套数据：" + why)

    # 燃油家用车
    subh("燃油家用车结构（我司 vs 市场）")
    fuel = R.get("fuel", {})
    if fuel.get("available") and fuel.get("rows"):
        rows = [[r["期间"], _f(r["我司燃油保费(万)"]),
                 _f(r["我司燃油保费占比%"]) + "%" if r["我司燃油保费占比%"] is not None else "—",
                 _f(r["市场燃油保费占比%"]) + "%" if r["市场燃油保费占比%"] is not None else "—"]
                for r in fuel["rows"]]
        out.append(_tbl(["期间", "我司燃油保费(万)", "我司燃油占比", "市场燃油占比"], rows, numcols=[1, 2, 3]))
        last = fuel["rows"][-1]
        if last.get("我司燃油保费占比%") is not None and last.get("市场燃油保费占比%") is not None:
            d = last["我司燃油保费占比%"] - last["市场燃油保费占比%"]
            note(f"我司燃油车保费占整体 {_f(last['我司燃油保费占比%'])}%，市场 {_f(last['市场燃油保费占比%'])}%，"
                 f"{'高于' if d >= 0 else '低于'}市场 {abs(d):.2f}pp；燃油依赖度偏高是中期结构风险点。")
    else:
        no_data("燃油家用车为月版独立文件，需与承保统计一起选中。")

    # 渠道结构
    subh("渠道结构：我司保费来源分布")
    ch = R.get("channel", {})
    if ch.get("available") and ch.get("me"):
        mech = ch["me"]
        cols = ["传统直销", "新渠道直销", "电话网络直销", "专业代理", "兼业代理", "保险经纪", "其他"]
        items = [(c, mech.get(c), _f(mech.get(c)) + "%" if mech.get(c) is not None else "—") for c in cols]
        note(f"我司本期签单保费 {_f(mech.get('保费(万)'))} 万元，各渠道占比如下：")
        out.append(_bars(items))
        if ch.get("rows"):
            prows = [[r["公司"], _f(r["保费(亿)"])] +
                     [_f(r.get(c)) + "%" if r.get(c) is not None else "—" for c in cols]
                     for r in ch["rows"]]
            subh("主要同业渠道占比对比")
            out.append(_tbl(["公司", "保费(亿)"] + cols, prows, numcols=list(range(1, 2 + len(cols)))))
    else:
        no_data("公司渠道数据来自平台运行情况文件。")

    # 平台运营漏斗
    subh("平台运营：询价→确认→签单→续保")
    pf = R.get("platform", {})
    if pf.get("available") and pf.get("rows"):
        rows = [[r["险种"], r.get("口径", "全省"), _f(r["询价月"], 0), _f(r["确认月"], 0),
                 _f(r["确认比%"]) + "%" if r["确认比%"] is not None else "—",
                 _f(r["签单件数"], 0), _f(r["续保件数"], 0),
                 _f(r["续保率%"]) + "%" if r["续保率%"] is not None else "—"]
                for r in pf["rows"]]
        out.append(_tbl(["险种", "口径", "询价", "确认", "确认率", "签单件", "续保件", "续保率"],
                        rows, numcols=[1, 2, 3, 4, 5, 6, 7]))
        note("平台数据把保费结果前推到「询价→确认→签单→续保」过程漏斗，用于定位转化率偏低的地市与险种。")
    else:
        no_data("平台运行数据（询价/确认/签单件数/续保率）。")

    # 分车型明细
    subh("分车型：全量 / 新车 × 投保 / 起保")
    ct = R.get("cartype", {})
    if ct.get("available") and ct.get("rows"):
        rows = [[r["口径"], r["类别"], _f(r["市场保费(亿)"]), _f(r["我司保费(亿)"]),
                 _f(r["我司份额%"]) + "%" if r["我司份额%"] is not None else "—", r["记录数"]]
                for r in ct["rows"]]
        out.append(_tbl(["口径", "类别", "市场(亿)", "我司(亿)", "份额", "记录数"], rows, numcols=[2, 3, 4, 5]))
        note("分车型为明细级数据（分公司/地市 × 使用性质 × 车辆种类 × 渠道），此处按口径汇总，完整明细见源文件。")
    else:
        no_data("分车型 7 卷分卷包需解压成 xlsx 后一起选中。")
    return out


def render_mobile(R: dict) -> str:
    """手机端报告：底部 7 标签切换，首页含总结与建议；所有数字口径与桌面版一致。"""
    mt, me, ne = R["market_total"], R["me_kpi"], R["ne"]
    mkt, city, diag = R["market"], R["city"], R["diag"]
    cx = _ctx(R)
    periods, cur, pdesc = cx["periods"], cx["cur"], cx["pdesc"]
    period_label = cx["label"]
    act = cx["active"]
    plain = lambda s: str(s).replace("<b>", "").replace("</b>", "")

    def sub_tabs(prefix, periods, active=1):
        return ("<div class='subtabs'>" + "".join(
            f"<div class='subtab{' on' if i == active else ''}' data-s='{prefix}-{p}'>{p}</div>"
            for i, p in enumerate(periods)) + "</div>")

    def card(title, body):
        return f"<div class='card'><div class='h'>{title}</div>{body}</div>"

    out = [
        "<!DOCTYPE html><html lang='zh-CN'><head><meta charset='UTF-8'>",
        "<meta name='viewport' content='width=device-width,initial-scale=1.0,viewport-fit=cover'>",
        f"<title>{period_label} 车险承保分析（手机版）</title><style>{MOBILE_CSS}</style></head><body>",
        f"<div class='m-top'><div class='t'>车险承保深度分析 · 手机版</div>",
        f"<div class='s'>{period_label} ｜ {C.ME_SHORT} ｜ {cx['ver_label']} ｜ 数据仅存本机</div></div>",
        "<div class='m-wrap'>",
    ]

    # ---------- 面板 1：概览（首页 = 总结与建议 + KPI + 核心结论）----------
    catch, nec, gs = R["catchup"], R["ne_catchup"], R["gap_summary"]
    sign_gap = R.get("sign_gap", {})
    gap_src = "源表直减" if sign_gap.get("同期直读") else "同比反推"
    p0 = [a for a in R.get("actions", []) if a["级别"] == "P0"][:3]
    if not p0:
        p0 = R.get("actions", [])[:3]
    acts_html = "".join(
        f"<div class='ai'>{a['主题']}：{a['动作']}</div>" for a in p0)
    top3 = "".join(
        f"<div class='row'><span class='n'>{i+1}</span><span class='tx'>{plain(h)}</span></div>"
        for i, h in enumerate(R["highlights"][:3]))

    out.append("<div class='m-panel active' id='p-overview'>")
    tr0 = R.get("trend") or {}
    if tr0.get("available"):
        jc = "ok" if tr0.get("tag_cls") == "ok" else "warn"
        out.append(f"<div class='card' style='border-left:4px solid #B8860B'>"
                   f"<div class='h'>最新周追踪 · {tr0['week_label']} "
                   f"<span class='badge {jc}'>{tr0.get('tag','')}</span></div>"
                   f"<p class='note' style='margin:0'>{tr0.get('verdict','')}</p>"
                   f"<p class='note' style='margin:6px 0 0'>最新周份额 <b>{_f(tr0.get('wk_share'))}%</b>、"
                   f"年累计份额 <b>{_f(tr0.get('shW'))}%</b>（{tr0['month_label']}末 {_f(tr0.get('shM'))}%）；"
                   f"点底部「势」查看完整对比。</p></div>")
    out.append("<div class='sum'><div class='st'>经营速览 · 系统自动生成</div>"
               f"<div class='lead'>全口径签单同比净减 <b>{_f(abs(sign_gap['净减(万)']),0)} 万元</b>（{gap_src}）；"
               f"分板块口径净少做 <b>{_f(abs(gs['净缺口(万)']),0)} 万元</b>；"
               f"要追平市场，剩余 {catch['剩余周数']} 周需新增 <b>{_f(catch['追平需新增(万)'],0)} 万元</b>"
               f"（周均 {_f(catch['周均需增(万)'],0)} 万）；新能源渗透补至市场可再增 <b>{_f(nec['可增保费(万)'],0)} 万元</b>。</div>"
               "<div class='at' style='font-size:11px;opacity:.82;margin-bottom:5px;letter-spacing:.08em'>三条关键判断</div>"
               + top3
               + "<div class='acts'><div class='at'>立即行动 · 优先三件事</div>" + acts_html + "</div></div>")

    ne_gap_m = (ne[cur]["我司新能源占比%"] - ne[cur]["市场新能源占比%"]
                if ne[cur]["我司新能源占比%"] is not None and ne[cur]["市场新能源占比%"] is not None else None)
    kpis = [
        (_f(mt[cur]["本期"] / 10000, 2) + "亿", f"本{cur}签单", _signed(mt[cur]["同比%"]), ""),
        (_f(mt["年"]["本期"] / 10000, 2) + "亿", "年累计签单", _signed(mt["年"]["同比%"]), "warn"),
        (_f(me[cur]["份额%"]) + "%", f"我司{cur}份额", f"第 {me[cur]['排名']}", "gold"),
        (_f(me["年"]["份额%"]) + "%", "我司年份额", f"第 {me['年']['排名']} · {_signed(me['年']['同比%'])}", "gold"),
        (_f(R["cr5"]) + "%", "年 CR5", "头部集中", ""),
        (_f(ne[cur]["市场新能源占比%"]) + "%", "市场新能源渗透", "结构性机会", "ok"),
        (_f(ne[cur]["我司新能源占比%"]) + "%", "我司新能源渗透", (f"{'高于' if ne_gap_m >= 0 else '低于'}市场 {abs(ne_gap_m):.2f}pp" if ne_gap_m is not None else ""), "ok"),
        (_f(nec["可增保费(万)"], 0) + "万", "新能源补齐可增", f"缺口 {_f(nec['缺口pp'])}pp", "ok"),
    ]
    out.append("<div class='kpis'>" + "".join(
        f"<div class='kpi'><div class='v {k}'>{v}</div><div class='l'>{l}</div><div class='d'>{d}</div></div>"
        for v, l, d, k in kpis) + "</div>")
    out.append(card("核心结论（规则自动生成，换数据自动重算）",
                    "<ul>" + "".join(f"<li>{h}</li>" for h in R["highlights"]) + "</ul>"))
    out.append("<p class='note'>↑ 点击底部标签，可分别查看市场、地市、结构、决策、配套与自检明细。</p>")
    out.append("</div>")

    # ---------- 面板 2：市场 ----------
    out.append("<div class='m-panel' id='p-market'>")
    out.append(card("市场总览",
                    f"<p>全省年累计签单 <mark>{_f(mt['年']['本期'])} 万元</mark>，CR5 <mark>{_f(R['cr5'])}%</mark>，"
                    "人保、平安、太保稳居前三。</p>"))
    mv = [[pdesc.get(p, p), _f(mt[p]["本期"]), _signed(mt[p]["同比%"])] for p in periods]
    out.append(_tbl(["期间", "签单保费(万)", "同比"], mv, numcols=[1, 2]))
    out.append(f"<div class='subh'>主体排名（点标签切换{'/'.join(periods)}）</div>")
    out.append(sub_tabs("mk", periods, act))
    for i, p in enumerate(periods):
        rows, mf = [], []
        for _, r in mkt.head(20).iterrows():
            rows.append([str(r["公司"]), _f(r[f"{p}保费(万)"]),
                         f"<span class='{_cls(r[f'{p}同比%'])}'>{_signed(r[f'{p}同比%'])}</span>",
                         _f(r[f"{p}份额%"]) + "%"])
            mf.append(r["公司"] == C.ME_SHORT)
        out.append(f"<div class='subpanel{' on' if i == act else ''}' id='mk-{p}'>" +
                   _tbl(["公司", "保费(万)", "同比", "份额"], rows, me_flags=mf, numcols=[1, 2, 3]) + "</div>")
    bars = [(str(r["公司"]), r["年保费(万)"], _f(r["年份额%"]) + "%") for _, r in mkt.head(10).iterrows()]
    out.append("<div class='subh'>年签单 TOP10 份额（我司金色）</div>")
    out.append(_bars(bars, me_key=C.ME_SHORT))
    out.append("<div class='subh'>我司定位</div>")
    vs = [[pdesc.get(p, p), _f(me[p]["份额%"]) + "%", f"第 {me[p]['排名']}", _signed(me[p]["同比%"])]
          for p in periods]
    out.append(_tbl(["期间", "份额", "排名", "同比"], vs, numcols=[1, 3]))
    out.append("</div>")

    # ---------- 面板 3：地市 ----------
    out.append("<div class='m-panel' id='p-city'>")
    out.append(f"<div class='subh'>地市竞争（点标签切换{'/'.join(periods)}）</div>")
    out.append(sub_tabs("ct", periods, act))
    for i, p in enumerate(periods):
        rows = []
        for _, r in city.iterrows():
            rows.append([str(r["地市"]), _f(r[f"大盘_{p}"]), _f(r[f"我司_{p}"]),
                         _f(r[f"份额_{p}"]) + "%",
                         f"<span class='{_cls(r[f'同比_{p}'])}'>{_signed(r[f'同比_{p}'])}</span>"])
        out.append(f"<div class='subpanel{' on' if i == act else ''}' id='ct-{p}'>" +
                   _tbl(["地市", "大盘(万)", "我司(万)", "份额", "同比"], rows, numcols=[1, 2, 3, 4]) + "</div>")
    out.append("<div class='subh'>强弱诊断：份额水平 × 同比趋势</div>")
    drows = []
    for _, r in diag.iterrows():
        badge, gap, yoy = str(r["诊断"]), r["份额差(pp)"], r["我司同比%"]
        bcls = "warn" if ("失速" in badge or "洼地" in badge or "落后" in badge) else ("ok" if ("巩固" in badge or "向好" in badge) else "")
        tag = f"<span class='badge {bcls}'>{badge}</span>" if bcls else badge
        drows.append([str(r["地市"]), _f(r["我司份额%"]) + "%",
                      f"<span class='{_cls(gap)}'>{_signed(gap, 2, 'pp')}</span>",
                      f"<span class='{_cls(yoy)}'>{_signed(yoy)}</span>", tag])
    out.append(_tbl(["地市", "我司份额", "份额差", "我司同比", "诊断"], drows, numcols=[1, 2, 3]))
    alerts = R.get("alerts", [])
    if alerts:
        ali = "".join(f"<li><b>{a['地市']}</b> 同比 <b class='neg'>{a['我司同比%']:+.2f}%</b>，{a['研判']}。</li>" for a in alerts)
        out.append("<div class='callout'><span class='tag' style='color:var(--danger)'>异动预警 · 跌幅前三</span><ul>" + ali + "</ul></div>")
    out.append("</div>")

    # ---------- 面板 4：结构 ----------
    out.append("<div class='m-panel' id='p-structure'>")
    out.append(card("新能源专题",
                    "<p>市场新能源保持高增长、传统非新能源普遍负增长——新能源是最确定的结构性机会。</p>"))
    nrows = []
    for p in periods:
        n = ne[p]
        nrows.append([pdesc.get(p, p), _f(n["市场新能源占比%"]) + "%", _f(n["我司新能源占比%"]) + "%",
                      f"<span class='{_cls(n['市场新能源同比%'])}'>{_signed(n['市场新能源同比%'],1)}</span>",
                      f"<span class='{_cls(n['市场非新能源同比%'])}'>{_signed(n['市场非新能源同比%'],1)}</span>"])
    out.append(_tbl(["期间", "市场NE占比", "我司NE占比", "NE同比", "非NE同比"], nrows, numcols=[1, 2, 3, 4]))
    out.append(f"<div class='subh'>板块 × 能源（本{cur}口径）</div>")
    srows = [[r["能源"], r["板块"], _f(r["本期保费(万)"]),
              f"<span class='{_cls(r['同比%'])}'>{_signed(r['同比%'])}</span>"] for _, r in R["seg"].iterrows()]
    out.append(_tbl(["能源", "板块", "保费(万)", "同比"], srows, numcols=[2, 3]))
    out.append("<div class='callout'><span class='tag'>核心洞察</span>货车新能源增速极为突出"
               "（营业2吨以下 +82.6%、2-10吨 +148.8%、10吨以上 +170.1%），"
               "而对应非新能源大幅负增长——新能源正快速渗透营运货车场景。</div>")
    out.append("<div class='subh'>地市新能源渗透率（年累计）</div>")
    cn = [[str(r["地市"]), _f(r["新能源占比_年"]) + "%", str(r["排名_年"])] for _, r in R["city_ne"].iterrows()]
    out.append(_tbl(["地市", "NE占比", "排名"], cn, numcols=[1]))
    out.append(f"<div class='subh'>定价系数（{'/'.join(periods)}，系数高=定价更充分）</div>")
    out.append("<p class='note'>折扣率与定价系数方向相反，只并列、不叠加解读。</p>")
    out.append(sub_tabs("pr", periods, 0))
    pr = R["price"]
    for i, p in enumerate(periods):
        sub = pr[pr["期间"] == p]
        prows = [[r["能源"], r["车型"], _f(r["市场定价系数"], 4), _f(r["我司定价系数"], 4),
                  _signed(r["差异"], 4, "")] for _, r in sub.iterrows()]
        out.append(f"<div class='subpanel{' on' if i == 0 else ''}' id='pr-{p}'>" +
                   _tbl(["能源", "车型", "市场系数", "我司系数", "差异"], prows, numcols=[2, 3, 4]) + "</div>")
    out.append("<div class='subh'>家用车结构 · 交强 vs 商业</div>")
    hrows = [[r["期间"], r["口径"], _f(r["交强险(万)"]), _f(r["商业险(万)"]), _f(r["交强险占比%"]) + "%"]
             for _, r in R["house"].iterrows()]
    out.append(_tbl(["期间", "口径", "交强险(万)", "商业险(万)", "交强占比"], hrows, numcols=[2, 3, 4]))
    out.append("<div class='subh'>起保口径交叉验证</div>")
    qb = R["qb"]
    qrows = []
    for _, r in qb.iterrows():
        diff = (r["签单保费(万)"] - r["起保保费(万)"]) if (r["签单保费(万)"] is not None and r["起保保费(万)"] is not None) else None
        qrows.append([r["期间"], _f(r["签单保费(万)"]), _f(r["起保保费(万)"]), _f(diff),
                      _signed(r["起保同比%"])])
    out.append(_tbl(["期间", "签单(万)", "起保(万)", "签单−起保", "起保同比"], qrows, numcols=[1, 2, 3, 4]))
    out.append("</div>")

    # ---------- 面板 5：决策 ----------
    out.append("<div class='m-panel' id='p-decision'>")
    out.append("<div class='callout'><span class='tag'>一句话：把百分比翻译成钱</span>"
               f"签单全口径净减 <b>{_f(abs(sign_gap['净减(万)']),0)} 万</b>、分板块口径净少做 <b>{_f(abs(gs['净缺口(万)']),0)} 万</b>；"
               f"追平市场需新增 <b>{_f(catch['追平需新增(万)'],0)} 万</b>"
               f"（周均 {_f(catch['周均需增(万)'],0)} 万）；新能源补至市场可增 <b>{_f(nec['可增保费(万)'],0)} 万</b>。</div>")
    out.append("<div class='subh'>板块缺口量化（年累计，负值=失血）</div>")
    sgrows = [[r["能源"], r["板块"], f"<span class='{_cls(r['缺口(万)'])}'>{_f(r['缺口(万)'])}</span>",
               _signed(r["我司同比%"]), _signed(r["跑输市场(pp)"], 2, "pp")]
              for _, r in R["seg_gap"].iterrows()]
    out.append(_tbl(["能源", "板块", "缺口(万)", "我司同比", "跑输市场"], sgrows, numcols=[2, 3, 4]))
    out.append("<div class='subh'>份额洼地 · 每 +0.5pp 的金额含义</div>")
    shg = R["share_gap"]
    if len(shg):
        shrows = [[r["地市"], _f(r["我司份额%"]) + "%", _signed(r["份额差(pp)"], 2, "pp"),
                   f"≈ {_f(r['每+0.5pp≈(万)'],0)} 万"] for _, r in shg.head(6).iterrows()]
        out.append(_tbl(["地市", "我司份额", "份额差", "每+0.5pp可增"], shrows, numcols=[1, 2, 3]))
    out.append("<div class='subh'>四象限 · 集中度</div>")
    qc = R["quad_count"]
    my_quad = R["quadrant"][R["quadrant"]["公司"] == C.ME_SHORT]
    quad_note = (f"我司落入「{my_quad.iloc[0]['象限']}」象限。" if len(my_quad) else "我司象限见完整表。")
    out.append(f"<p class='note'>双高 {qc.get('双高（份额升·跑赢）',0)} 家、双低 {qc.get('双低（份额降·跑输）',0)} 家；"
               f"我司年同比 {_signed(me['年']['同比%'])}。{quad_note}</p>")
    crrows = [[r["指标"], _f(r["本期%"]) + "%", _f(r["同期%"]) + "%", _signed(r["变动(pp)"], 2, "pp")]
              for _, r in R["cr"].iterrows()]
    out.append(_tbl(["指标", "本期", "同期", "变动"], crrows, numcols=[1, 2, 3]))
    out.append("<div class='subh'>我司 vs 主要同业（年）</div>")
    prow = [[r["主体"], _f(r["年保费(亿)"]), _f(r["年份额%"]) + "%", _signed(r["年同比%"]),
             (_f(r["新能源渗透%"]) + "%" if r["新能源渗透%"] is not None else "—")]
            for _, r in R["peer"].iterrows()]
    out.append(_tbl(["主体", "年保费(亿)", "年份额", "年同比", "NE渗透"], prow, numcols=[1, 2, 3, 4],
                    me_flags=[("★" in str(row[0])) for row in prow]))
    out.append("<div class='subh'>行动派工单（问题—数字—动作—目标—时限）</div>")
    for a in R.get("actions", []):
        p = a["级别"]
        out.append(f"<div class='act {p.lower()}'><div class='ah'><span class='pri {p.lower()}'>{p}</span>"
                   f"<span class='at'>{a['主题']}</span></div>"
                   f"<div class='kv'><b>问题</b>{a['问题']}</div>"
                   f"<div class='kv'><b>数字</b>{a['数字']}</div>"
                   f"<div class='kv'><b>动作</b>{a['动作']}</div>"
                   f"<div class='grid'><div><span class='kv'><b>目标</b>{a['目标']}</span></div>"
                   f"<div><span class='kv'><b>时限</b>{a['时限']}</span></div></div></div>")
    out.append("</div>")

    # ---------- 面板 7：配套数据（v3.0 新增章节）----------
    out.append("<div class='m-panel' id='p-extra'>")
    out.append("<div class='subh'>月度版配套数据章节</div>")
    out.append("<p class='note'>本章对应桌面版第 12–15 章的燃油家用车、渠道结构、平台运营、分车型，"
               "数字口径与前文一致。配套文件未加载时各节会给出提示。</p>")
    out.extend(_render_v3_mobile(R, cx))
    out.append("</div>")

    # ---------- 面板 8：最新周趋势（v3.1）----------
    out.append("<div class='m-panel' id='p-trend'>")
    out.append("<div class='subh'>最新周 × 上月月报 · 跨期趋势</div>")
    out.extend(_render_trend_mobile(R))
    out.append("</div>")

    # ---------- 面板 6：自检 ----------
    out.append("<div class='m-panel' id='p-check'>")
    out.append("<div class='subh'>计算自检（生成时逐项执行）</div>")
    ckrows = []
    for c in R["checks"]:
        cls = "check-ok" if c["结果"] == "通过" else "check-warn"
        ckrows.append([c["项目"], f"<span class='{cls}'>{c['结果']}</span>", c["实测值"]])
    out.append(_tbl(["检查项", "结果", "实测值"], ckrows))
    out.append("<div class='subh'>口径与来源</div><ul>"
               f"<li><b>数据源</b>：{R['source'].split('/')[-1]}（{cx['ver_label']}）。</li>"
               "<li><b>份额</b> = 我司保费 ÷ 同地市同口径合计行；合计行只作分母不参与排名。</li>"
               "<li><b>同比</b>取源报表披露值；金额单位万元，比率为百分数数值。</li>"
               "<li><b>新能源口径</b>：新能源÷(新能源+非新能源)，分板块 5 类车型。</li>"
               "<li><b>排名</b>按保费降序、并列取最小名次。</li>"
               f"<li>本地离线生成于 {datetime.now().strftime('%Y-%m-%d %H:%M')}，数据不离开本机。</li></ul>")
    out.append("<div class='m-foot'>车险承保分析器 · " + cx["ver_label"] + " v" + C.VERSION +
               "<br>本报告由本地程序自动生成，指标统一口径并交叉校验</div>")
    out.append("</div>")

    # ---------- 底部标签栏 ----------
    tabs = [("p-overview", "概", "概览"), ("p-market", "市", "市场"), ("p-city", "地", "地市"),
            ("p-structure", "构", "结构"), ("p-trend", "势", "趋势"), ("p-decision", "策", "决策"),
            ("p-extra", "增", "配套"), ("p-check", "检", "自检")]
    out.append("<div class='tabbar'>" + "".join(
        f"<div class='tb{' on' if i == 0 else ''}' data-p='{pid}'><span class='ic'>{ic}</span><span>{lb}</span></div>"
        for i, (pid, ic, lb) in enumerate(tabs)) + "</div>")

    out.append("""<script>
document.querySelectorAll('.tb').forEach(function(b){b.addEventListener('click',function(){
  document.querySelectorAll('.tb').forEach(function(x){x.classList.remove('on')});
  document.querySelectorAll('.m-panel').forEach(function(x){x.classList.remove('active')});
  b.classList.add('on');
  var el=document.getElementById(b.getAttribute('data-p')); if(el)el.classList.add('active');
  window.scrollTo(0,0);
});});
document.querySelectorAll('.subtab').forEach(function(b){b.addEventListener('click',function(){
  var p=b.getAttribute('data-s').split('-')[0];
  document.querySelectorAll('.subtab').forEach(function(x){if(x.getAttribute('data-s').indexOf(p+'-')===0)x.classList.remove('on')});
  document.querySelectorAll('.subpanel').forEach(function(x){if(x.id.indexOf(p+'-')===0)x.classList.remove('on')});
  b.classList.add('on'); var el=document.getElementById(b.getAttribute('data-s')); if(el)el.classList.add('on');
});});
</script>""")
    out.append("</div></body></html>")
    return "".join(out)
