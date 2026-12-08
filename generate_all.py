# -*- coding: utf-8 -*-
"""统一生成入口：一期数据 → 承保 + 理赔专项 + 地市三险（省/地市/县）。

设计：三条链各自独立、失败互不影响；只做「路径编排」，不改任何分析口径。

用法：
    python generate_all.py --period 202611
    python generate_all.py --data-dir "D:\\...\\学习素材_202610"
    python generate_all.py --period 202611 --only underwriting   # 只跑承保
    python generate_all.py --period 202611 --only claims         # 只跑理赔
    python generate_all.py --period 202611 --only branch         # 只跑地市三险

产出（output/YYYYMM/）：
    ├─ underwriting/  车险承保深度分析报告.html / _手机版.html / .xlsx
    ├─ claims/        车险理赔专项分析报告.html / _手机版.html / .xlsx
    ├─ branch/        地市三险（C1省+地市三险对比、C3县支竞争，含Excel/HTML/CSV/ZIP）
    └─ 生成清单.txt
"""
from __future__ import annotations

import argparse
import os
import sys
import time
import traceback

ROOT = os.path.dirname(os.path.abspath(__file__))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)


def _banner(title):
    print("\n" + "=" * 64)
    print("  " + title)
    print("=" * 64)


def run_underwriting(ctx, outdir):
    """承保链：loader → analyzer → html_report → run.write_excel。"""
    import loader, analyzer, html_report
    from run import write_excel

    ctx.require("main")
    print("[承保] 读取主表:", os.path.basename(ctx.main))
    data = loader.load(ctx.main, extra_dir=ctx.base, week_path=ctx.week)
    if ctx.week:
        print("[承保] 叠加最新周:", os.path.basename(ctx.week))
    R = analyzer.analyze(data)
    R["source"] = ctx.main

    paths = []
    hp = os.path.join(outdir, "车险承保深度分析报告.html")
    with open(hp, "w", encoding="utf-8") as f:
        f.write(html_report.render(R))
    paths.append(hp)
    mp = os.path.join(outdir, "车险承保深度分析报告_手机版.html")
    with open(mp, "w", encoding="utf-8") as f:
        f.write(html_report.render_mobile(R))
    paths.append(mp)
    xp = os.path.join(outdir, "车险承保深度分析报告.xlsx")
    write_excel(R, xp)
    paths.append(xp)

    print("[承保] 核心结论：")
    for h in R.get("highlights", [])[:8]:
        print("   -", str(h).replace("<b>", "").replace("</b>", ""))
    return paths


def run_claims(ctx, outdir):
    """理赔链：claims_report.main 的等价流程，走统一路径上下文。"""
    import data_context as DC
    DC.configure_claims(ctx)
    ctx.require("platform")
    print("[理赔] 读取平台运行表:", os.path.basename(ctx.platform))

    import claims_data as K
    import claims_drivers as D
    import residual_split as RS
    import coverage_audit as CA
    import caliber_check as CC
    import claims_report as CR

    data = K.load(ctx.platform)
    R = CR.build_model(data)
    claims, _ = D.peer_claims(data=data)
    comb = D.combined_claims(claims)
    segdec = D.segment_decomposition(D.segment_weights(), D.baseline_rates(data))
    R["drivers"] = {
        "main": D.main_structure(), "fuel": D.fuel_structure(), "week": D.week_structure(),
        "cartype": D.cartype_structure(), "claims": claims,
        "combined": comb, "segments": segdec,
        "verify": D.verify_judgment(claims, comb, segdec, data),
        "split": RS.split(ctx.platform),
        "data_needs": RS.DATA_NEEDS,
        "coverage": CA.audit(), "caliber": CC.caliber_check(),
    }

    paths = []
    hp = os.path.join(outdir, "车险理赔专项分析报告.html")
    with open(hp, "w", encoding="utf-8") as f:
        f.write(CR.render(R))
    paths.append(hp)
    mp = os.path.join(outdir, "车险理赔专项分析报告_手机版.html")
    with open(mp, "w", encoding="utf-8") as f:
        f.write(CR.render_mobile(R))
    paths.append(mp)
    xp = os.path.join(outdir, "车险理赔专项分析明细.xlsx")
    CR.to_excel(R, xp)
    paths.append(xp)

    t = R["total"]
    p = CR._p
    print(f"[理赔] 综合：出险率 {p(t['me']['出险率'])} vs {p(t['market']['出险率'])}，"
          f"简单赔付率 {p(t['me']['简单赔付率'])} vs {p(t['market']['简单赔付率'])}，"
          f"满期赔付率 {p(t['me']['满期赔付率'])} vs {p(t['market']['满期赔付率'])}")
    return paths


def run_branch(ctx, outdir):
    """地市三险链：C1（省+地市，含赔付率/同比）+ C3（省+地市+县，保费）。

    行协表主体代码沿用行协口径 C002=国寿财险，与车险承保表的 GPIC 不同源，
    不可混用。C1/C3 各跑一次：C1 出三险对比+安责险/非车险专题，C3 出县支专题。
    """
    from branch_analysis.pipeline import analyze as branch_analyze

    ctx.require("c1", "c3")
    paths = []
    jobs = [
        ("C1", ctx.c1, ["anza", "nonmotor", "gap"]),
        ("C3", ctx.c3, ["county"]),
    ]
    month = f"{ctx.period[:4]}-{ctx.period[4:6]}" if len(str(ctx.period)) >= 6 else None
    for tag, path, topics in jobs:
        print(f"[三险/{tag}] 读取:", os.path.basename(path))
        r = branch_analyze(path, out_dir=outdir, month=month, topics=topics, job_id=tag.lower())
        paths += [r.report_path, r.zip_path]
        for t in r.topics:
            paths += list(t.files.values())
        print(f"[三险/{tag}] {r.stats['数据行数']} 行 / {r.stats['地市数']} 地市 / "
              f"{len(r.topics)} 专题")
        for h in r.highlights[:3]:
            print("   -", h)
        # C1 额外渲染一份三险对比手机版 HTML（工作台「行业总览」用）
        if tag == "C1":
            try:
                import branch_html
                csv_dir = os.path.join(os.path.dirname(r.report_path), "分表")
                branch_html_path = os.path.join(os.path.dirname(r.report_path),
                                                f"{ctx.period}_地市三险对比分析_手机版.html")
                branch_html.render_to(csv_dir, branch_html_path, month or ctx.period)
                paths.append(branch_html_path)
                print("[三险/C1] 三险对比手机版 HTML 已生成")
            except Exception as e:  # noqa: BLE001
                print(f"[三险/C1] 手机版 HTML 生成失败：{type(e).__name__}: {e}")

    # freeman 版两页面：工作台「行业总览」「县支分析」实际展示的就是这两个。
    # 从 C1/C3 原始 Excel 直出，不依赖 PostgreSQL；旧引擎报告保留备用。
    try:
        import freeman_excel
        fdir = os.path.join(outdir, "freeman")
        p1, p2 = freeman_excel.generate(ctx.c1, ctx.c3, str(ctx.period), fdir)
        paths += [p1, p2]
        print("[三险] freeman 版：河北财险单月全览 + 三险县区查询 已生成")
    except Exception as e:  # noqa: BLE001
        print(f"[三险] freeman 版页面生成失败：{type(e).__name__}: {e}")
        raise
    return paths


def main():
    ap = argparse.ArgumentParser(description="承保+理赔+地市三险 统一报告生成器")
    ap.add_argument("--period", help="期号 YYYYMM（定位 数据/YYYYMM 目录）")
    ap.add_argument("--data-dir", help="直接指定本期数据目录（优先于 --period）")
    ap.add_argument("--only", choices=["underwriting", "claims", "branch"],
                    help="只跑其中一条链（branch=地市三险：C1省地市 + C3县支）")
    ap.add_argument("--outdir", help="输出根目录（默认 output/期号）")
    a = ap.parse_args()

    import data_context as DC
    if a.data_dir:
        ctx = DC.DataContext.from_dir(a.data_dir, a.period)
    elif a.period:
        ctx = DC.DataContext.from_period(a.period)
    else:
        ap.error("请提供 --period 或 --data-dir")

    _banner("统一生成 · 数据清单")
    print(ctx.describe())

    root_out = a.outdir or os.path.join(ROOT, "output", ctx.period)
    os.makedirs(root_out, exist_ok=True)

    results = {}
    t0 = time.time()
    chains = []
    if a.only in (None, "underwriting"):
        chains.append(("承保", "underwriting", run_underwriting))
    if a.only in (None, "claims"):
        chains.append(("理赔", "claims", run_claims))
    if a.only in (None, "branch"):
        chains.append(("地市三险", "branch", run_branch))

    for label, key, fn in chains:
        _banner(f"生成 {label}报告")
        sub = os.path.join(root_out, key)
        os.makedirs(sub, exist_ok=True)
        try:
            paths = fn(ctx, sub)
            results[label] = ("成功", paths)
        except Exception as e:
            results[label] = ("失败", [f"{type(e).__name__}: {e}"])
            print(f"[{label}] 失败：{type(e).__name__}: {e}")
            traceback.print_exc()

    # 生成四模块工作台（外壳版 2 个 + 自包含单文件版 2 个），放在本期输出根目录
    # 仅三链全跑（未指定 --only）且全部成功时生成，否则报告不全会导致空 iframe / 内嵌缺文件
    if a.only is None and results and all(v[0] == "成功" for v in results.values()):
        try:
            import make_workbench
            wp_files = make_workbench.build(root_out, ctx.period)
            results["工作台"] = ("成功", wp_files)
        except Exception as e:  # noqa: BLE001
            results["工作台"] = ("失败", [f"{type(e).__name__}: {e}"])
            print(f"[工作台] 失败：{type(e).__name__}: {e}")

    _banner("生成结果")
    manifest = [f"期号：{ctx.period}", f"数据目录：{ctx.base}",
                f"生成时间：{time.strftime('%Y-%m-%d %H:%M:%S')}", ""]
    for label, (status, paths) in results.items():
        print(f"[{label}] {status}")
        manifest.append(f"[{label}] {status}")
        for p in paths:
            size = os.path.getsize(p) if os.path.exists(p) else 0
            print(f"   {p}  ({size:,} bytes)")
            manifest.append(f"   {p}  ({size:,} bytes)")
    with open(os.path.join(root_out, "生成清单.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(manifest))
    print(f"\n总耗时 {time.time() - t0:.1f} 秒；输出目录：{root_out}")

    # 有任一链失败则返回非零，便于 bat 感知
    return 0 if all(v[0] == "成功" for v in results.values()) else 2


if __name__ == "__main__":
    sys.exit(main())
