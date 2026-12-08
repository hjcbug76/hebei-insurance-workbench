# -*- coding: utf-8 -*-
"""车险承保分析器·精析版 - 主入口。

用法：
  python run.py                                   # 用内置样例，生成 HTML + Excel
  python run.py --input <车险Excel> --outdir <目录>
"""
from __future__ import annotations

import argparse
import os
from datetime import datetime

import pandas as pd

import analyzer
import html_report
import loader

DEFAULT_INPUT = "input/车险承保样例.xlsx"
OUTDIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "output")


def write_excel(R: dict, path: str):
    """写多 Sheet Excel：每张表都是「分析结论」而非原始数据搬运。"""
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    periods = R.get("periods", ["周", "月", "年"])
    cur = R.get("cur", "周")
    ver_label = "月度版（含周）" if R.get("version") == "monthly" else "周版"
    def _clean(df):
        return df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame(df)

    sheets = []
    # 说明
    info = pd.DataFrame([
        ["报告", "车险承保深度分析（" + ver_label + "）"],
        ["生成时间", datetime.now().strftime("%Y-%m-%d %H:%M")],
        ["数据源", os.path.basename(R["source"])],
        ["统计主体", "河北全省 + 12 地市 + 雄安新区"],
        ["我司", "国寿财险"],
        ["口径", "签单口径（投保确认时间）+ 起保口径（生效时间）"],
        ["时间维度", " / ".join(periods)],
        ["金额单位", "万元；比率为百分数数值"],
        ["份额口径", "我司保费 ÷ 同地市同口径合计行；合计行不参与排名"],
        ["新能源口径", "分板块 5 类车型，新能源÷(新能源+非新能源)"],
    ], columns=["项目", "内容"])
    sheets.append(("0_说明", info))

    # 核心结论
    hl = pd.DataFrame({"核心结论": [h.replace("<b>", "").replace("</b>", "") for h in R["highlights"]]})
    sheets.append(("1_核心结论", hl))

    # 市场总览（动态周期列）
    mkt_cols = ["公司"]
    for p in periods:
        mkt_cols += [f"{p}保费(万)", f"{p}同比%", f"{p}份额%"]
    mkt_cols.append("年排名")
    sheets.append(("2_市场总览", R["market"][mkt_cols].copy()))

    # 我司 KPI
    me_rows = []
    for p in periods:
        k = R["me_kpi"][p]
        me_rows.append([p, k["保费(万)"], k["份额%"], k["排名"], k["同比%"]])
    sheets.append(("3_我司KPI", pd.DataFrame(me_rows, columns=["期间", "保费(万)", "份额%", "排名", "同比%"])))

    # 地市竞争（年 + 当期）
    c = R["city"][["地市", "大盘_年", "我司_年", "份额_年", "排名_年", f"大盘_{cur}", f"份额_{cur}"]].copy()
    c.columns = ["地市", "大盘保费(万)年", "我司保费(万)年", "我司份额%年", "我司排名年", f"大盘保费(万){cur}", f"我司份额%{cur}"]
    sheets.append(("4_地市竞争", c))

    # 新能源总览
    ne_rows = []
    for p in periods:
        nn = R["ne"][p]
        ne_rows.append([p, nn["市场新能源(万)"], nn["市场非新能源(万)"], nn["市场新能源占比%"],
                        nn["我司新能源占比%"], nn["市场新能源同比%"], nn["市场非新能源同比%"]])
    sheets.append(("5_新能源总览", pd.DataFrame(ne_rows, columns=["期间", "市场NE(万)", "市场非NE(万)",
                    "市场NE占比%", "我司NE占比%", "NE同比%", "非NE同比%"])))

    sheets.append(("6_板块能源", R["seg"]))
    sheets.append(("7_地市新能源", R["city_ne"]))
    sheets.append(("8_公司新能源TOP", R["comp_ne"].head(20)))
    sheets.append(("9_定价系数", R["price"]))
    sheets.append(("10_家用车结构", R["house"]))
    sheets.append(("11_起保口径", R["qb"]))
    sheets.append(("12_强弱诊断", R["diag"]))
    if R.get("alerts"):
        adf = pd.DataFrame(R["alerts"])
        adf.columns = ["地市", "我司同比%", "份额%", "份额差(pp)", "诊断", "研判"]
        sheets.append(("13_异动预警", adf))

    # ---- v2.0 新增分析表 ----
    if R.get("seg_gap") is not None and len(R["seg_gap"]):
        sheets.append(("14_板块缺口量化", R["seg_gap"]))
    if R.get("share_gap") is not None and len(R["share_gap"]):
        sheets.append(("15_份额洼地金额", R["share_gap"]))
    if R.get("quadrant") is not None and len(R["quadrant"]):
        sheets.append(("16_四象限", R["quadrant"]))
    if R.get("cr") is not None and len(R["cr"]):
        sheets.append(("17_集中度CR", R["cr"]))
    if R.get("peer") is not None and len(R["peer"]):
        sheets.append(("18_同业对标", R["peer"]))
    # 追赶测算 / 新能源补齐 / 两套口径净缺口 汇总为一张"金额化总表"
    ca, nec, gs = R["catchup"], R["ne_catchup"], R["gap_summary"]
    sg0 = R.get("sign_gap", {})
    money_rows = [
        ["【全口径·签单】本期(万)", sg0.get("本期(万)")],
        ["【全口径·签单】源表同期(万)", sg0.get("同期(万)")],
        ["【全口径·签单】同比净减(万)", sg0.get("净减(万)")],
        ["【分板块】失血合计(万)", gs["失血合计(万)"]],
        ["【分板块】对冲增量(万)", gs["对冲增量(万)"]],
        ["【分板块】净缺口(万)", gs["净缺口(万)"]],
        ["追平市场需新增(万)", ca["追平需新增(万)"]],
        ["剩余周数", ca["剩余周数"]],
        ["周均需增(万)", ca["周均需增(万)"]],
        ["占当前周保费%", ca["占当前周保费%"]],
        ["我司年NE渗透%", nec["我司NE渗透%"]],
        ["市场年NE渗透%", nec["市场NE渗透%"]],
        ["NE渗透缺口pp", nec["缺口pp"]],
        ["NE补齐可增(万)", nec["可增保费(万)"]],
        ["NE补齐增幅%", nec["增幅%"]],
    ]
    sheets.append(("19_金额化总表", pd.DataFrame(money_rows, columns=["指标", "数值"])))
    if R.get("actions"):
        act = pd.DataFrame(R["actions"])
        act.columns = ["级别", "主题", "问题", "数字", "动作", "目标", "时限"]
        sheets.append(("20_行动派工单", act))
    if R.get("checks"):
        chk = pd.DataFrame(R["checks"])
        sheets.append(("21_计算自检", chk))
    # 定价系数三口径（替换原单口径表，保留列名兼容）
    if R.get("price") is not None and "期间" in R["price"].columns:
        sheets.append(("22_定价系数三口径", R["price"]))

    # ---- v3.0 新增分析表 ----
    fu = R.get("fuel", {})
    if fu.get("available") and fu.get("rows"):
        sheets.append(("23_燃油家用车", pd.DataFrame(fu["rows"])))
    ch = R.get("channel", {})
    if ch.get("available") and ch.get("rows"):
        sheets.append(("24_渠道结构", pd.DataFrame(ch["rows"])))
    pf = R.get("platform", {})
    if pf.get("available") and pf.get("rows"):
        sheets.append(("25_平台运营漏斗", pd.DataFrame(pf["rows"])))
    ct = R.get("cartype", {})
    if ct.get("available") and ct.get("rows"):
        sheets.append(("26_分车型汇总", pd.DataFrame(ct["rows"])))

    # ---- v3.1 最新周 × 上月趋势（放在最前，时效性最强）----
    tr = R.get("trend") or {}
    if tr.get("available"):
        def _pad5(r):
            r = list(r)
            return r + [""] * (5 - len(r)) if len(r) < 5 else r[:5]

        trows = [_pad5(["【年累计口径 · {:s} 月末（{:s}） → 最新（{:s}）】".format(
            tr.get("month_label", ""), tr.get("month_asof", ""), tr.get("week_asof", ""))])]
        trows += [_pad5(r) for r in tr.get("cum", [])]
        trows.append(_pad5([f"【最新周单点 · {tr.get('week_label', '')}】"]))
        trows += [_pad5(r) for r in tr.get("week_only", [])]
        trows.append(_pad5(["【日均节奏 · 消除天数差异】"]))
        trows += [_pad5(r) for r in tr.get("pace", [])]
        if tr.get("city"):
            trows.append(_pad5(["【地市年累计份额迁移】"]))
            trows += [_pad5(r) for r in tr.get("city", [])]
        tdf = pd.DataFrame(trows, columns=["指标 / 期间 / 地市", "基准值", "最新值", "变化", "判读"])
        sheets.insert(1, ("0B_最新周趋势", tdf))
        sheets.insert(2, ("0C_趋势判断", pd.DataFrame(
            [["趋势标签", tr.get("tag", "")],
             ["区间", f"{tr.get('month_label','')} → {tr.get('week_label','')}"],
             ["综合判断", tr.get("verdict", "")]] +
            [["信号", txt] for txt, _ in tr.get("signals", [])] +
            [["口径说明", n] for n in tr.get("notes", [])],
            columns=["项目", "内容"])))

    with pd.ExcelWriter(path, engine="openpyxl") as w:
        for name, df in sheets:
            _clean(df).to_excel(w, sheet_name=name, index=False)
        # 基础样式
        from openpyxl.styles import Font, PatternFill, Alignment
        hb = PatternFill("solid", fgColor="1F3864")
        for ws in w.book.worksheets:
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = hb
                cell.alignment = Alignment(vertical="center")
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = min(30, max(10, max((len(str(c.value or "")) for c in col), default=10) + 2))
                ws.column_dimensions[col[0].column_letter].width = width
    return path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default=DEFAULT_INPUT)
    ap.add_argument("--outdir", default=OUTDIR)
    ap.add_argument("--extradata", default=None,
                    help="配套数据目录（平台运行/燃油家用车/分车型解压后的 xlsx）；"
                         "默认取主表所在目录")
    ap.add_argument("--week", default=None,
                    help="可选：最新周（周版承保情况统计）文件路径；"
                         "叠加后报告增加「最新周 × 上月月报」跨期趋势对比。"
                         "缺省时在同目录自动查找最新周表。")
    args = ap.parse_args()

    os.makedirs(args.outdir, exist_ok=True)
    print("1/5 解析 Excel ...")
    data = loader.load(args.input, extra_dir=args.extradata, week_path=args.week)
    print("2/5 计算指标与诊断 ...")
    R = analyzer.analyze(data)
    print("3/5 生成 HTML 报告（桌面版 + 手机版）...")
    html_path = os.path.join(args.outdir, "车险承保深度分析报告.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_report.render(R))
    mobile_path = os.path.join(args.outdir, "车险承保深度分析报告_手机版.html")
    with open(mobile_path, "w", encoding="utf-8") as f:
        f.write(html_report.render_mobile(R))
    print("4/5 生成 Excel 报告 ...")
    xlsx_path = os.path.join(args.outdir, "车险承保深度分析报告.xlsx")
    write_excel(R, xlsx_path)
    print("5/5 完成")

    print("\n完成：")
    print("  HTML(桌面):", html_path, os.path.getsize(html_path), "bytes")
    print("  HTML(手机):", mobile_path, os.path.getsize(mobile_path), "bytes")
    print("  Excel:", xlsx_path, os.path.getsize(xlsx_path), "bytes")
    print("\n核心结论：")
    for h in R["highlights"]:
        print("  -", h.replace("<b>", "").replace("</b>", ""))


if __name__ == "__main__":
    main()
