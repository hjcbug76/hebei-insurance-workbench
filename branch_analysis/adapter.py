# -*- coding: utf-8 -*-
"""输入适配器：把宽表 / 中文列名的 Excel 转成标准长表，并生成输入模板。

零数据库依赖。原始月报（14 个 sheet、三级嵌套表头）属于另一套格式，
本模块会给出明确提示，引导使用「标准输入模板」或已完成转换的宽表。
"""
from __future__ import annotations

import os
from collections import OrderedDict

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .loader import (REQUIRED_COLUMNS, normalize_month, standardize_columns,
                     DataFormatError)

# 宽表：险种大类 -> 五个核心指标的列名（与 hb_pf_b_wide / PG 导出一致）
WIDE_CATEGORY_MAP = OrderedDict([
    ("车险", dict(
        prem="motor_total_premium_cumulative", cur="motor_total_premium_current",
        yoy="motor_total_yoy_pct", claim="motor_total_claim_amount",
        lr="motor_total_simple_loss_ratio_pct")),
    ("农险", dict(
        prem="agri_total_premium_cumulative", cur="agri_total_premium_current",
        yoy="agri_total_yoy_pct", claim="agri_total_claim_amount",
        lr="agri_total_simple_loss_ratio_pct")),
    ("非农非车险", dict(
        prem="nonmotor_total_premium_cumulative", cur="nonmotor_total_premium_current",
        yoy="nonmotor_total_yoy_pct", claim="nonmotor_total_claim_amount",
        lr="nonmotor_total_simple_loss_ratio_pct")),
    ("全险种", dict(
        prem="total_premium_cumulative", cur="total_premium_current",
        yoy="total_yoy_pct", claim="total_claim_cumulative",
        lr="total_simple_loss_ratio_pct")),
])

WIDE_DIM_ALIASES = {
    "company_code": ["company_code", "公司代码", "主体代码", "机构代码"],
    "company_name": ["company_name", "公司名称", "主体名称", "机构名称"],
    "region": ["region", "地市", "地区", "region_name", "地市名称"],
    "region_code": ["region_code", "地市代码", "地区代码"],
    "data_grain": ["data_grain", "粒度", "数据粒度"],
    "report_month": ["report_month", "报告期", "月份"],
}


def _find_col(df: pd.DataFrame, aliases: list) -> str | None:
    lookup = {str(c).strip().lower(): c for c in df.columns}
    for a in aliases:
        if a.lower() in lookup:
            return lookup[a.lower()]
    return None


def wide_to_long(df: pd.DataFrame, month: str | None = None) -> pd.DataFrame:
    """宽表（每险种一组指标列）→ 标准长表。"""
    df, _ = standardize_columns(df)
    cols = {str(c).strip().lower(): c for c in df.columns}

    dims = {}
    for std, aliases in WIDE_DIM_ALIASES.items():
        dims[std] = _find_col(df, aliases)

    for must in ("company_code", "company_name", "data_grain"):
        if dims[must] is None:
            raise DataFormatError(
                f"宽表缺少维度列 {must}（可用别名：{'/'.join(WIDE_DIM_ALIASES[must])}）。")

    if dims["report_month"] is None and not month:
        raise DataFormatError("宽表未提供 report_month（报告期）列，请在页面上手工填写报告期。")

    frames = []
    for cat, m in WIDE_CATEGORY_MAP.items():
        prem = cols.get(m["prem"])
        if prem is None:
            continue
        rec = {
            "report_month": (month if month else df[dims["report_month"]]),
            "data_grain": df[dims["data_grain"]],
            "region_code": df[dims["region_code"]] if dims["region_code"] else None,
            "region": df[dims["region"]] if dims["region"] else None,
            "company_code": df[dims["company_code"]],
            "company_name": df[dims["company_name"]],
            "category": cat,
            "premium_cumulative": df[prem],
        }
        for std, key in (("premium_current", "cur"), ("yoy_pct", "yoy"),
                         ("claim_amount", "claim"), ("loss_ratio_pct", "lr")):
            c = cols.get(m[key])
            rec[std] = df[c] if c is not None else None
        frames.append(pd.DataFrame(rec))

    if not frames:
        raise DataFormatError(
            "未找到任何险种指标列（如 motor_total_premium_cumulative）。\n"
            "若是原始多表头月报，请先使用转换结果或下载「标准输入模板」整理。")

    out = pd.concat(frames, ignore_index=True)
    out.loc[out["data_grain"].astype(str).str.contains("province", case=False, na=False),
            ["region", "region_code"]] = None
    return out[REQUIRED_COLUMNS]


# ---------------------------------------------------------------- 输入模板
TEMPLATE_ROWS = [
    ["2026-09", "province_by_company", None, None, "ALL", "全省合计", "车险",
     3378589.81, 404600.02, -0.39, 2448581.68, 72.47],
    ["2026-09", "province_by_company", None, None, "C002", "中国人寿财险河北省分公司", "车险",
     125658.74, 14137.10, -1.13, 116509.14, 92.72],
    ["2026-09", "province_by_company", None, None, "C003", "人保财险河北省分公司", "车险",
     1219104.91, 145000.00, 1.20, 880000.00, 72.18],
    ["2026-09", "city_by_company", "130100", "石家庄", "ALL", "全市合计", "车险",
     612000.50, 72000.00, 0.85, 430000.00, 70.26],
    ["2026-09", "city_by_company", "130100", "石家庄", "C002", "中国人寿财险河北省分公司", "车险",
     23500.10, 2800.00, 2.10, 19800.00, 84.25],
    ["2026-09", "city_by_company", "130100", "石家庄", "C003", "人保财险河北省分公司", "车险",
     220000.00, 26000.00, 1.50, 150000.00, 68.18],
    ["2026-09", "city_by_company", "130600", "保定", "ALL", "全市合计", "农险",
     68000.00, 4200.00, -2.30, 30000.00, 44.12],
    ["2026-09", "city_by_company", "130600", "保定", "C002", "中国人寿财险河北省分公司", "农险",
     6100.00, 380.00, 5.60, 3200.00, 52.46],
]

COLUMN_DOCS = [
    ("report_month", "报告期", "文本/日期", "是", "如 2026-09、202609、2026年9月"),
    ("data_grain", "数据粒度", "文本", "是", "province_by_company（省级）/ city_by_company（地市级）"),
    ("region_code", "地市代码", "文本", "否", "省级行留空，如 130100"),
    ("region", "地市名称", "文本", "否", "省级行留空，如 石家庄"),
    ("company_code", "公司代码", "文本", "是", "合计行必须填 ALL；其余填主体代码，如 C002"),
    ("company_name", "公司名称", "文本", "是", "合计行建议填「全省合计」"),
    ("category", "险种类别", "文本", "是", "车险 / 农险 / 非农非车险 / 全险种，可按需增减"),
    ("premium_cumulative", "累计保费(万元)", "数值", "是", "本年累计保费"),
    ("premium_current", "当月保费(万元)", "数值", "否", "本期/当月保费"),
    ("yoy_pct", "累计同比(%)", "数值", "否", "如 -1.58 表示 -1.58%，不要再除以 100"),
    ("claim_amount", "累计赔款(万元)", "数值", "否", "本年累计赔款"),
    ("loss_ratio_pct", "简单赔付率(%)", "数值", "否", "如 81.15 表示 81.15%"),
]


def build_template(path: str) -> str:
    """生成标准输入模板 Excel（含填写说明 + 示例数据）。"""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb = Workbook()

    ws = wb.active
    ws.title = "填写说明"
    ws["A1"] = "标准输入模板 · 财险地市三险分析器"
    ws["A1"].font = Font(name="微软雅黑", size=16, bold=True, color="1F3864")
    notes = [
        "",
        "1. 请在「market_data」工作表中按第 1 行表头填写数据；sheet 名可以改，程序会自动查找。",
        "2. 列名支持英文标准名，也支持常见中文名（如「累计保费」「公司名称」），程序会自动映射。",
        "3. 每个 (粒度 + 地市 + 险种类别) 组合必须有且仅有一行 company_code = ALL 的合计行。",
        "4. ALL 行是行业总量与份额分母；程序不会把 ALL 行计入明细求和或排名，请勿重复汇总。",
        "5. 金额单位统一为万元，比率单位统一为百分数数值（41.32 表示 41.32%）。",
        "6. 空值请留空或填 -，不要填 0；0 会被当作真实业务值参与计算。",
        "7. 也支持直接导入宽表（每个险种一组指标列），程序会自动逆透视成标准长表。",
        "8. 本程序完全离线运行，不连接数据库，数据不会上传到任何服务器。",
        "",
        "字段清单：",
    ]
    for i, t in enumerate(notes, 2):
        ws.cell(row=i, column=1, value=t).font = Font(name="微软雅黑", size=10, color="404040")

    head_row = 2 + len(notes)
    headers = ["标准列名", "中文含义", "类型", "必需", "说明"]
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=head_row, column=j, value=h)
        c.font = Font(name="微软雅黑", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(COLUMN_DOCS, head_row + 1):
        for j, v in enumerate(row, 1):
            ws.cell(row=i, column=j, value=v).font = Font(name="微软雅黑", size=10)
    for j, w in enumerate([24, 20, 12, 8, 58], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.column_dimensions["A"].width = 24

    wd = wb.create_sheet("market_data")
    for j, col in enumerate(REQUIRED_COLUMNS, 1):
        c = wd.cell(row=1, column=j, value=col)
        c.font = Font(name="微软雅黑", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(TEMPLATE_ROWS, 2):
        for j, v in enumerate(row, 1):
            wd.cell(row=i, column=j, value=v)
    for j in range(1, len(REQUIRED_COLUMNS) + 1):
        wd.column_dimensions[get_column_letter(j)].width = 22 if j in (6, 7) else 17
    wd.freeze_panes = "A2"
    wd.auto_filter.ref = f"A1:{get_column_letter(len(REQUIRED_COLUMNS))}{len(TEMPLATE_ROWS) + 1}"

    wb.save(path)
    return path


def inspect_unknown(path: str) -> str:
    """对无法识别的文件给出可读的诊断信息。"""
    try:
        xls = pd.ExcelFile(path)
        lines = [f"文件包含 {len(xls.sheet_names)} 个工作表：{xls.sheet_names[:15]}"]
        for s in xls.sheet_names[:2]:
            head = pd.read_excel(path, sheet_name=s, nrows=4, header=None)
            lines.append(f"工作表「{s}」前几行预览：{head.astype(str).values.tolist()[:2]}")
        return "\n".join(lines)
    except Exception as exc:                          # noqa: BLE001
        return f"无法解析该文件：{exc}"
