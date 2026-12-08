# -*- coding: utf-8 -*-
"""分表编排：把一份导入的 Excel 按规则拆成 8 张（可增减）分析分表。

默认分表清单：
    0_说明          口径、数据源、参数与导航
    1_三险总览      省级各险种：行业/我司/份额/同比/赔付率/排名/对手份额
    2_地市份额矩阵  地市 × 险种 的我司份额与保费
    3_{险种}地市    各险种地市明细（按导入数据中的实际险种动态生成）
    ...
    N_地市对手对比  各地市保费 TOP N 主体 + 我司
    N_强弱项诊断    份额/增速相对全省均值的偏离与标注
可选：
    8_标准化明细    导入表转换后的标准长表，供对账复核
"""
from __future__ import annotations

import os
from collections import OrderedDict
from datetime import datetime

import pandas as pd

from . import metrics as M
from .loader import MarketData

DEFAULT_DETAIL_CATEGORIES = ["车险", "农险", "非农非车险"]


def resolve_detail_categories(md: MarketData, requested=None) -> list:
    """地市明细分表用哪些险种：优先用户勾选，否则取常见三类，再兜底取实际类别。"""
    cats = md.categories
    if requested:
        return [c for c in requested if c in cats]
    common = [c for c in DEFAULT_DETAIL_CATEGORIES if c in cats]
    return common or cats[:3]


def _cover_table(md: MarketData, me_code: str, me_name: str,
                 peers: list, top_n: int, sheet_names: list) -> pd.DataFrame:
    rows = [
        ("报告名称", "我司各地市 车险 / 农险 / 非农非车险 对比分析"),
        ("报告期", md.report_month),
        ("分析主体", f"{me_name}（{me_code}）"),
        ("数据源文件", os.path.basename(md.source_path)),
        ("来源工作表", md.sheet_name or "-"),
        ("识别格式", {"long": "标准长表", "wide_mapped": "宽表（自动逆透视）"}.get(md.mode, md.mode)),
        ("数据规模", f"{len(md.df)} 行 / {len(md.cities)} 个地市 / {md.company_count} 家主体 / "
                     f"{len(md.categories)} 个险种类别"),
        ("对比对手", "、".join(peers) if peers else "（未设置）"),
        ("每地市展示主体数", f"TOP {top_n} + 我司"),
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("", ""),
        ("口径 1", "份额 = 我司保费 ÷ 同粒度同地市同险种 ALL 行保费；ALL 行=全部主体加总，"
                   "绝不混入明细求和。"),
        ("口径 2", "同比为源报表累计同比 =（本年累计 − 上年同期累计）/ 上年同期累计，单位 %。"),
        ("口径 3", "赔付率 = 累计赔款 ÷ 累计保费，单位 %。"),
        ("口径 4", "排名按累计保费降序，ALL 行不参与排名；金额单位为万元。"),
        ("口径 5", "黄底行为我司数据；强弱诊断以「全省份额」为基准，差值单位为百分点(pp)。"),
        ("", ""),
        ("分表导航", " → ".join(sheet_names)),
        ("模块说明", "本程序不依赖数据库、不联网；输入 Excel，输出多 Sheet Excel 报告与分表 CSV。"),
    ]
    for i, w in enumerate(md.warnings, 1):
        rows.append((f"数据提示 {i}", w))
    return pd.DataFrame(rows, columns=["项目", "内容"])


def compute_sheets(md: MarketData, me_code: str, me_name: str,
                   peers: list, top_n: int = 8,
                   detail_categories: list | None = None,
                   include_raw: bool = False,
                   county_mode: bool = False) -> "OrderedDict[str, pd.DataFrame]":
    """计算全部分表，返回 {分表名: DataFrame}（有序）。

    county_mode=True（县支口径，如行协 C3 表）：不输出省级汇总「1_三险总览」，
    其余分表编号顺延。
    """
    peer_names = dict(zip(md.companies()["company_code"].astype(str),
                          md.companies()["company_name"].astype(str)))
    cats = md.categories
    detail = resolve_detail_categories(md, detail_categories)

    summary = M.province_summary(md, me_code, peers, peer_names)
    matrix = M.city_matrix(md, me_code)
    city_tables = OrderedDict()
    for cat in detail:
        city_tables[cat] = M.city_summary(md, cat, me_code)

    comp_frames = []
    for cat in cats:
        t = M.city_competitors(md, cat, me_code, top_n)
        if len(t):
            comp_frames.append(t)
    competitors = (pd.concat(comp_frames, ignore_index=True) if comp_frames
                   else pd.DataFrame(columns=["地市", "险种类别", "公司编码", "公司名称",
                                              "累计保费(万)", "份额%", "累计同比%",
                                              "赔付率%", "是否我司"]))
    diagnose = M.diagnose(md, me_code)

    names = ["0_说明"]
    if county_mode:
        names.append("1_地市份额矩阵")
        first_detail = 2
        idx_comp = 2 + len(detail)
    else:
        names.append("1_三险总览")
        names.append("2_地市份额矩阵")
        first_detail = 3
        idx_comp = 3 + len(detail)
    names += [f"{i}_{cat}地市" for i, cat in enumerate(detail, first_detail)]
    names += [f"{idx_comp}_地市对手对比", f"{idx_comp + 1}_强弱项诊断"]
    if include_raw:
        names.append(f"{idx_comp + 2}_标准化明细")

    sheets = OrderedDict()
    sheets["0_说明"] = _cover_table(md, me_code, me_name, peers, top_n, names)
    if not county_mode:
        sheets["1_三险总览"] = summary
    base = 1 if county_mode else 2
    sheets[f"{base}_地市份额矩阵"] = matrix
    for i, cat in enumerate(detail, base + 1):
        sheets[f"{i}_{cat}地市"] = city_tables[cat]
    sheets[f"{idx_comp}_地市对手对比"] = competitors
    sheets[f"{idx_comp + 1}_强弱项诊断"] = diagnose
    if include_raw:
        sheets[f"{idx_comp + 2}_标准化明细"] = md.df.copy()
    return sheets


def sheet_titles(sheets) -> list:
    return [{"name": k, "rows": int(len(v)), "cols": int(len(v.columns))}
            for k, v in sheets.items()]
