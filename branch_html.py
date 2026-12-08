# -*- coding: utf-8 -*-
"""把地市三险（C1）分表渲染成自包含手机版 HTML（Tab 切换，风格同微信分享版）。

输入：branch 引擎产出的 分表/*.csv（1_三险总览 / 2_地市份额矩阵 / 6_地市对手对比 / 7_强弱项诊断）
输出：单文件 HTML，供工作台「行业总览」Tab 直接内嵌/打开。
不改任何分析口径，只做展示。
"""
from __future__ import annotations

import os
import pandas as pd

CSS = """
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
border-top:1px solid var(--rule);padding-bottom:env(safe-area-inset-bottom);box-shadow:0 -2px 12px rgba(0,0,0,.07)}
.tabbar .tb{flex:1;min-width:0;border:0;background:none;font-family:inherit;cursor:pointer;
padding:8px 1px 7px;color:var(--muted);font-size:11px;display:flex;flex-direction:column;align-items:center;gap:3px}
.tabbar .tb .ic{width:25px;height:25px;border-radius:7px;background:var(--bg2);color:var(--muted);
display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:700}
.tabbar .tb.on{color:var(--accent);font-weight:700}
.tabbar .tb.on .ic{background:var(--accent);color:#fff}
.card{background:#fff;border:1px solid var(--rule);padding:13px;margin:11px 0;border-radius:2px}
.card>.h{font-size:14px;font-weight:700;color:var(--accent);margin:0 0 10px;padding-left:9px;border-left:3px solid var(--accent2)}
.note{font-size:11px;color:var(--muted);line-height:1.6;margin:6px 0}
.kpis{display:grid;grid-template-columns:repeat(2,1fr);gap:8px;margin:10px 0}
.kpi{background:#fff;border:1px solid var(--rule);border-left:3px solid var(--accent);padding:9px 10px;min-width:0}
.kpi .v{font-size:18px;font-weight:700;color:var(--accent);line-height:1.2;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.kpi .v.gold{color:var(--accent2)}
.kpi .l{font-size:11px;color:var(--muted);margin-top:3px}
.sum{background:linear-gradient(135deg,#1F3864,#2E4E84);color:#fff;border-radius:3px;padding:14px 13px;margin:10px 0}
.sum .st{font-size:10px;letter-spacing:.14em;opacity:.8;margin-bottom:8px}
.sum .lead{font-size:13px;line-height:1.7}
.sum .lead b{color:#FFD980}
.table-wrap{overflow-x:auto;margin:10px -2px;border:1px solid var(--rule);background:#fff;-webkit-overflow-scrolling:touch}
.table-wrap table{font-size:12px;min-width:100%;width:auto;border-collapse:collapse}
.table-wrap thead th{background:var(--accent);color:#fff;padding:7px 9px;font-size:11px;white-space:nowrap;text-align:left}
.table-wrap tbody td{padding:6px 9px;font-size:12px;white-space:nowrap;border-bottom:1px solid #EEE}
.table-wrap thead th:first-child,.table-wrap tbody td:first-child{position:sticky;left:0;z-index:2;background:#fff}
.table-wrap thead th:first-child{background:var(--accent);color:#fff}
.table-wrap td.num,.table-wrap th.num{text-align:right;font-variant-numeric:tabular-nums}
@media print{body{padding:0}.tabbar,.m-top{display:none}.m-panel{display:block!important;page-break-after:always}.m-wrap{padding:0}}
"""


def _fmt(v, digits=2, pct=False):
    try:
        if pd.isna(v):
            return "—"
        n = float(v)
        return f"{n:,.{digits}f}" + ("%" if pct else "")
    except (ValueError, TypeError):
        return str(v)


def _table(df: pd.DataFrame, pct_cols=()) -> str:
    head = "".join(f"<th>{c}</th>" for c in df.columns)
    rows = []
    for _, r in df.iterrows():
        cells = []
        for c in df.columns:
            v = r[c]
            cls = "num" if pd.api.types.is_numeric_dtype(df[c]) else ""
            txt = _fmt(v) if isinstance(v, (int, float)) else str(v)
            cells.append(f'<td class="{cls}">{txt}</td>')
        rows.append("<tr>" + "".join(cells) + "</tr>")
    return f'<div class="table-wrap"><table><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'


def render(csv_dir: str, period: str = "") -> str:
    """从分表 CSV 渲染手机版 HTML。csv_dir = branch/c1/分表。"""
    def load(tag):
        hits = [f for f in os.listdir(csv_dir) if f.startswith(tag) and f.endswith(".csv")]
        if not hits:
            return None
        return pd.read_csv(os.path.join(csv_dir, sorted(hits)[0]))

    ov = load("01_")       # 三险总览
    city = load("02_")     # 地市份额矩阵
    peer = load("06_")     # 地市对手对比
    diag = load("07_")     # 强弱项诊断

    me_row = ov[ov["险种类别"] == "车险"].iloc[0] if ov is not None and len(ov) else None
    panels = []

    # 概览
    if me_row is not None:
        share = _fmt(me_row.get("我司份额%"), 2, True)
        prem = _fmt(me_row.get("我司累计保费(万)") / 10000, 2)
        rank = me_row.get("我司排名", "—")
        kp = f"""<div class='kpis'>
          <div class='kpi'><div class='v'>{share}</div><div class='l'>车险我司份额<br>排名 {rank}</div></div>
          <div class='kpi'><div class='v gold'>{prem} 亿</div><div class='l'>车险我司累计保费</div></div>
        </div>"""
        lead = (f"2026 年行业总览：车险我司份额 {share}（第 {rank}），农险份额 "
                f"{_fmt(ov[ov['险种类别']=='农险']['我司份额%'].iloc[0],2,True) if len(ov[ov['险种类别']=='农险']) else '—'}，"
                f"非农非车险份额 {_fmt(ov[ov['险种类别']=='非农非车险']['我司份额%'].iloc[0],2,True) if len(ov[ov['险种类别']=='非农非车险']) else '—'}。")
    else:
        kp, lead = "", "行业总览数据加载中。"

    panels.append(("p-ov", "总览", "览", f"""<div class='sum'><div class='st'>核心结论</div><div class='lead'>{lead}</div></div>
      {kp}<div class='card'><div class='h'>三险总览（我司 vs 全省）</div>{_table(ov) if ov is not None else ''}</div>
      <div class='note'>口径：行协 C1 分险种月报；C002=国寿财险。含赔款/赔付率与同比，与车险承保表（GPIC）不同源，不可混用。</div>"""))

    # 地市
    panels.append(("p-city", "地市", "地", f"""<div class='card'><div class='h'>12 地市份额矩阵（分险种）</div>
      {_table(city) if city is not None else ''}</div>
      <div class='note'>份额 = 我司保费 ÷ 同地市同险种行业合计。可横向滚动查看。</div>"""))

    # 对手 / 诊断
    body = ""
    if peer is not None:
        body += f"<div class='card'><div class='h'>地市对手对比</div>{_table(peer.head(60))}</div>"
    if diag is not None:
        body += f"<div class='card'><div class='h'>强弱项诊断</div>{_table(diag)}</div>"
    panels.append(("p-peer", "对手", "手", body or "<div class='note'>暂无对手数据</div>"))

    # 说明
    panels.append(("p-note", "说明", "明", """<div class='card'><div class='h'>口径说明</div>
      <div class='note'>· 数据来源：行协 C1《河北省财产险公司分险种业务月度报表》，覆盖全省 + 12 地市 × 45 主体；<br>
      · 三险 = 车险 / 农险 / 非农非车险，另有全险种合计；<br>
      · 保费单位万元，累计为年累计；<br>
      · 赔付率=累计赔款÷累计保费；同比为源表直给；<br>
      · 主体代码 C002=国寿财险，与车险承保分析器的 GPIC 代码不同源；<br>
      · 安责险专题见单独 HTML（C1 子险种下钻）。</div></div>"""))

    panel_html = "".join(
        f"<div class='m-panel{' active' if i == 0 else ''}' id='{pid}'>{content}</div>"
        for i, (pid, _, _, content) in enumerate(panels))
    tab_html = "".join(
        f"<div class='tb{' on' if i == 0 else ''}' data-p='{pid}'><span class='ic'>{ic}</span><span>{label}</span></div>"
        for i, (pid, label, ic, _) in enumerate(panels))

    return (f"<!DOCTYPE html><html lang='zh-CN'><head><meta charset='UTF-8'>"
            f"<meta name='viewport' content='width=device-width,initial-scale=1.0'>"
            f"<title>{period} 地市三险对比分析（行业总览）</title><style>{CSS}</style></head><body>"
            f"<div class='m-top'><div class='t'>地市三险对比分析 · 行业总览</div>"
            f"<div class='s'>{period} · 全省 + 12 地市 × 45 主体 ｜ 国寿财险(C002) ｜ 行协 C1 口径</div></div>"
            f"<div class='m-wrap'>{panel_html}</div><div class='tabbar'>{tab_html}</div>"
            f"<script>document.querySelectorAll('.tb').forEach(function(b){{b.addEventListener('click',function(){{"
            f"document.querySelectorAll('.tb').forEach(function(x){{x.classList.remove('on')}});"
            f"document.querySelectorAll('.m-panel').forEach(function(x){{x.classList.remove('active')}});"
            f"b.classList.add('on');document.getElementById(b.dataset.p).classList.add('active');"
            f"window.scrollTo(0,0)}})}})</script></body></html>")


def render_to(csv_dir: str, out_path: str, period: str = "") -> str:
    """渲染并写入指定 HTML 路径，返回路径。"""
    html = render(csv_dir, period)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    return out_path


def main():
    import argparse
    ap = argparse.ArgumentParser(description="三险对比手机版HTML生成器")
    ap.add_argument("--csv-dir", required=True, help="branch/c1/分表 目录")
    ap.add_argument("--out", required=True, help="输出 HTML 路径")
    ap.add_argument("--period", default="", help="报告期，如 2026-10")
    a = ap.parse_args()
    html = render(a.csv_dir, a.period)
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(html)
    print("已生成:", a.out)


if __name__ == "__main__":
    main()
