# -*- coding: utf-8 -*-
"""车险理赔深入分析 · 双版本一键生成器（长期标准入口）

默认（秒级）：读现有 _claims_deep_data.json，一次渲染「内部版 + 对外快照版」。
--full     ：先重跑 extract → build → channel 三条提取链，再渲染两版。
            源表变动或换期时才需要；需 数据/YYYYMM/ 下备齐 7 类报表。

两版同源、同时产出、同时校验，不允许只生成其中一版——避免上会版与对外版口径漂移。

用法：
  python build_claims_versions.py                    # 双版本重渲染
  python build_claims_versions.py --full             # 全链重算 + 双版本
  python build_claims_versions.py --full --period 202611
"""
import argparse
import hashlib
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))

EXTRACT_CHAIN = [
    "claims_deep_extract.py",   # 平台运行全字段（商业/交强 51 列）
    "claims_deep_build.py",     # C1 公司/地市 + 平台地市 + 分车型立方体
    "claims_deep_channel.py",   # 渠道立方体 + 三因子 + 漏斗 + 改善空间
]
RENDER_CHAIN = [
    "claims_deep_report.py",    # 内部版（上会用，15 章 13 表）
    "claims_public_report.py",  # 对外版（只留结论，0 表 0 脚本）
]

# 两版都必须出现的结论性数字（换期后需同步更新本清单）
COMMON_KEYS = ["91.40%", "75.27%", "22,069", "13,459", "13.92pp", "10,120", "+0.37%", "3.62%"]
INTERNAL_ONLY = ["P0-1", "P0-2", "P0-3", "对数分解"]
PUBLIC_FORBIDDEN = ["<table", "GPIC", "PICC", "专业代理业务", "六座以下", "保定市", "廊坊市"]


def md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 16), b""):
            h.update(block)
    return h.hexdigest()


def run(script, env):
    p = os.path.join(ROOT, script)
    if not os.path.exists(p):
        raise RuntimeError(f"缺少脚本：{p}")
    print(f"\n>>> {script}")
    r = subprocess.run([sys.executable, p], cwd=ROOT, env=env)
    if r.returncode != 0:
        raise RuntimeError(f"{script} 返回码 {r.returncode}，双版本生成中止")


def verify(path, period, public):
    if not os.path.exists(path):
        raise RuntimeError(f"未产出文件：{path}")
    h = open(path, encoding="utf-8").read()
    tag = "对外版" if public else "内部版"
    if h.lower().count("<script") != 0:
        raise RuntimeError(f"{tag}含 <script>，违反静态快照要求")
    if f"{period}" not in h:
        raise RuntimeError(f"{tag}未标注期次 {period}")
    for k in COMMON_KEYS:
        if k not in h:
            raise RuntimeError(f"{tag}缺关键结论数 {k}")
    if public:
        for k in PUBLIC_FORBIDDEN:
            if k in h:
                raise RuntimeError(f"对外版含明细节/内部代码：{k}")
    else:
        for k in INTERNAL_ONLY:
            if k not in h:
                raise RuntimeError(f"内部版缺 {k}")
        if h.count("<table") < 10:
            raise RuntimeError("内部版明细表数量异常（<10），疑似被误裁剪")
    return len(h.encode("utf-8")), h.count("<table"), md5(path)


def main():
    ap = argparse.ArgumentParser(description="车险理赔双版本一键生成器")
    ap.add_argument("--full", action="store_true", help="先重跑三条提取链（源表变动/换期时用）")
    ap.add_argument("--period", default=os.environ.get("CLAIMS_PERIOD", "202610"), help="期号 YYYYMM")
    args = ap.parse_args()
    period = args.period
    if not re.fullmatch(r"\d{6}", period):
        raise SystemExit(f"期号格式错误：{period}（应为 YYYYMM）")

    env = os.environ.copy()
    env["CLAIMS_PERIOD"] = period
    env.setdefault("PYTHONIOENCODING", "utf-8")

    print("=" * 68)
    print(f"车险理赔深入分析 · 双版本生成器 | 期次 {period} | {'全链重算' if args.full else '双版重渲染'}")
    print("=" * 68)

    if args.full:
        data_dir = os.path.join(ROOT, "数据", period)
        if not os.path.isdir(data_dir):
            raise SystemExit(f"找不到源表目录：{data_dir}")
        for s in EXTRACT_CHAIN:
            run(s, env)
        j = os.path.join(ROOT, "_claims_deep_data.json")
        if not os.path.exists(j):
            raise RuntimeError("提取链未产出 _claims_deep_data.json")
    else:
        j = os.path.join(ROOT, "_claims_deep_data.json")
        if not os.path.exists(j):
            raise SystemExit(f"缺少 {j}，请先用 --full 跑一次提取链")

    for s in RENDER_CHAIN:
        run(s, env)

    outdir = os.path.join(ROOT, "output", period, "claims")
    internal = os.path.join(outdir, f"车险理赔深入分析_双轨协同版_{period}.html")
    public = os.path.join(outdir, f"车险理赔深入分析_对外快照版_{period}.html")
    bi, ti, mi = verify(internal, period, public=False)
    bp, tp, mp = verify(public, period, public=True)

    print("\n" + "=" * 68)
    print("双版本校验通过（同源同时产出）")
    print(f"  内部版  {os.path.basename(internal):<44} {bi:>8,} B  表 {ti:>2}  script 0  MD5 {mi}")
    print(f"  对外版  {os.path.basename(public):<44} {bp:>8,} B  表 {tp:>2}  script 0  MD5 {mp}")
    print(f"  输出目录：{outdir}")
    print("=" * 68)
    print("提醒：MD5 含生成时间戳，每次重渲染都会变；果办壳校验需同一轮改 EXPECT_REPORT_MD5 → 重建 → G1–G5。")


if __name__ == "__main__":
    main()
