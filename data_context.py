# -*- coding: utf-8 -*-
"""统一数据上下文：按「期」定位一批报表，供承保链与理赔链共用。

约定（每月一批，放在 数据/YYYYMM/ 下）：
    数据/202611/
        ├─ *承保情况统计*.xlsx       月报主表（不含"最新周"字样）
        ├─ *最新周*.xlsx             最新周承保统计（可选）
        ├─ *平台运行情况*.xlsx       车险平台运行（理赔专项主数据源）
        ├─ *燃油家用车*.xlsx         燃油家用车（可选）
        ├─ 分车型/解包/*.xlsx         分车型解压件（可选）
        ├─ C1*分险种业务月度报表*.xlsx  行协C1（地市三险：省+地市，必填）
        ├─ C2*分渠道业务月度报表*.xlsx  行协C2（可选，渠道视角预留）
        └─ C3*县支机构保费收入*.xlsx    行协C3（地市三险：省+地市+县，必填）

用法：
    ctx = DataContext.from_period("202611")     # 自动在 数据/YYYYMM 下发现
    ctx = DataContext.from_dir(r"D:\\...\\学习素材_202610")  # 指定任意目录
    ctx.main / ctx.platform / ctx.week / ctx.fuel / ctx.cartype_dir / ctx.period

设计要点：
  - 只做「文件发现」，不改任何计数字段与口径，保证换期不改数字逻辑。
  - 所有模式用通配，不带日期戳；同类多文件时优先取最新修改时间。
  - configure_claims(ctx) 一次性把路径注入理赔链各模块，避免散落改动。
"""
from __future__ import annotations

import glob
import os
from datetime import datetime

ROOT = os.path.dirname(os.path.abspath(__file__))
DATA_ROOT = os.path.join(ROOT, "数据")


def _newest(paths):
    """同类多文件取修改时间最新的一个。"""
    paths = [p for p in paths if p]
    if not paths:
        return None
    try:
        return max(paths, key=lambda p: os.path.getmtime(p))
    except OSError:
        return sorted(paths)[-1]


def _find(base, *patterns, exclude=()):
    hits = []
    for p in patterns:
        hits += glob.glob(os.path.join(base, "**", p), recursive=True)
    hits = [h for h in hits if not any(x in os.path.basename(h) for x in exclude)]
    return _newest(hits)


class DataContext:
    def __init__(self, base, period=None):
        self.base = os.path.abspath(base)
        self.period = period or os.path.basename(self.base.rstrip(os.sep))
        self.main = _find(self.base, "*承保情况统计*.xlsx", exclude=("最新周", "~$"))
        self.week = _find(self.base, "*最新周*.xlsx", exclude=("~$",))
        self.platform = _find(self.base, "*平台运行情况*.xlsx", exclude=("~$",))
        self.fuel = _find(self.base, "*燃油家用车*.xlsx", exclude=("~$",))
        # 行协报表（地市三险链）：C1 分险种=省+地市；C3 县支=省+地市+县
        self.c1 = _find(self.base, "C1*分险种业务月度报表*.xlsx",
                        "*分险种业务月度报表*.xlsx", exclude=("~$",))
        self.c2 = _find(self.base, "C2*分渠道业务月度报表*.xlsx",
                        "*分渠道业务月度报表*.xlsx", exclude=("~$",))
        self.c3 = _find(self.base, "C3*县支机构保费收入*.xlsx",
                        "*县支机构保费收入*.xlsx", exclude=("~$",))
        ct = None
        for cand in (os.path.join(self.base, "分车型", "解包"),
                     os.path.join(self.base, "分车型")):
            if os.path.isdir(cand) and glob.glob(os.path.join(cand, "*.xlsx")):
                ct = cand
                break
        self.cartype_dir = ct

    @classmethod
    def from_dir(cls, base, period=None):
        if not base or not os.path.isdir(base):
            raise FileNotFoundError(f"数据目录不存在：{base}")
        return cls(base, period)

    @classmethod
    def from_period(cls, period):
        """先按绝对/相对路径尝试，再按 数据/YYYYMM 定位。"""
        if os.path.isdir(period):
            return cls(period, os.path.basename(os.path.abspath(period.rstrip(os.sep))))
        return cls.from_dir(os.path.join(DATA_ROOT, str(period)), str(period))

    def require(self, *names):
        miss = [n for n in names if not getattr(self, n)]
        if miss:
            raise FileNotFoundError(
                f"期 {self.period} 缺少文件：{', '.join(miss)}\n"
                f"数据目录：{self.base}\n"
                f"发现情况：main={self.main} platform={self.platform} "
                f"week={self.week} fuel={self.fuel} cartype={self.cartype_dir}")

    def describe(self):
        def short(p):
            return os.path.basename(p) if p else "—（无）"
        return "\n".join([
            f"期号：{self.period}",
            f"数据目录：{self.base}",
            f"  月报主表：{short(self.main)}",
            f"  最新周表：{short(self.week)}",
            f"  平台运行：{short(self.platform)}",
            f"  燃油家用：{short(self.fuel)}",
            f"  分车型目录：{self.cartype_dir or '—（无）'}",
            f"  行协C1(省+地市)：{short(self.c1)}",
            f"  行协C3(县支)：{short(self.c3)}",
        ])


def configure_claims(ctx):
    """把数据目录一次性注入理赔链各模块（只改路径，不动口径）。

    必须在 import 理赔子模块之后、调用其分析函数之前执行。
    """
    import claims_data as K
    import claims_drivers as D
    import coverage_audit as CA
    import caliber_check as CC

    # 主表 / 平台 / 周表 / 分车型 路径
    K.DEFAULT_BASE = ctx.base
    D.BASE = ctx.base
    D.MAIN = ctx.main
    D.PLATFORM = ctx.platform
    D.WEEK = ctx.week
    D.CARTYPE_FOLDER = ctx.cartype_dir

    CA.BASE = ctx.base
    CA.MAIN = ctx.main
    CA.PLATFORM = ctx.platform
    CA.CT = ctx.cartype_dir

    CC.BASE = ctx.base
    CC.MAIN = ctx.main
    CC.CT = ctx.cartype_dir
    return ctx


if __name__ == "__main__":
    import sys
    arg = sys.argv[1] if len(sys.argv) > 1 else "学习素材_202610"
    c = DataContext.from_dir(arg) if os.path.isdir(arg) else DataContext.from_period(arg)
    print(c.describe())
