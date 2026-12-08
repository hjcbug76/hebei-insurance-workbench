# -*- coding: utf-8 -*-
"""数据加载与标准化（独立运行版）。

支持三种输入形态，均不依赖数据库：
  1. 标准长表：sheet 名任意，含 12 个标准列（英文或常见中文列名）
  2. 标准长表（中文列名）：自动映射到标准列
  3. 宽表：一列一个指标（如 motor_total_premium_cumulative），自动逆透视成标准长表

标准列：
    report_month / data_grain / region_code / region /
    company_code / company_name / category /
    premium_cumulative / premium_current / yoy_pct /
    claim_amount / loss_ratio_pct

关键约定：每个 (粒度, 地市, 类别) 组合都必须有一行 company_code='ALL'，
作为份额分母与行业总量来源；ALL 行绝不参与明细求和与排名。
"""
from __future__ import annotations

import datetime as _dt
import os
import re
from dataclasses import dataclass, field
from typing import Optional

import pandas as pd

REQUIRED_COLUMNS = [
    "report_month", "data_grain", "region_code", "region",
    "company_code", "company_name", "category",
    "premium_cumulative", "premium_current", "yoy_pct",
    "claim_amount", "loss_ratio_pct",
]

NUMERIC_COLUMNS = [
    "premium_cumulative", "premium_current", "yoy_pct",
    "claim_amount", "loss_ratio_pct",
]

TEXT_COLUMNS = [
    "report_month", "data_grain", "region_code", "region",
    "company_code", "company_name", "category",
]

ALL_COMPANY = "ALL"

# 常见中文/异名列 -> 标准列名
COLUMN_ALIASES = {
    "报告期": "report_month", "月份": "report_month", "统计月份": "report_month",
    "数据月份": "report_month", "年月": "report_month",
    "粒度": "data_grain", "数据粒度": "data_grain", "统计粒度": "data_grain",
    "地市代码": "region_code", "地区代码": "region_code", "区域代码": "region_code",
    "地市": "region", "地区": "region", "地市名称": "region", "地区名称": "region",
    "公司代码": "company_code", "主体代码": "company_code", "机构代码": "company_code",
    "公司名称": "company_name", "主体名称": "company_name", "机构名称": "company_name",
    "险种类别": "category", "险种": "category", "类别": "category", "险种大类": "category",
    "累计保费": "premium_cumulative", "累计保费(万元)": "premium_cumulative",
    "累计保费收入": "premium_cumulative", "本年累计保费": "premium_cumulative",
    "当月保费": "premium_current", "本期保费": "premium_current",
    "本期保费(万元)": "premium_current", "当月保费(万元)": "premium_current",
    "累计同比": "yoy_pct", "累计同比(%)": "yoy_pct", "同比": "yoy_pct",
    "同比增速": "yoy_pct", "累计同比%": "yoy_pct",
    "累计赔款": "claim_amount", "赔款金额": "claim_amount",
    "累计赔款(万元)": "claim_amount", "已决赔款": "claim_amount",
    "简单赔付率": "loss_ratio_pct", "赔付率": "loss_ratio_pct",
    "赔付率(%)": "loss_ratio_pct", "简单赔付率%": "loss_ratio_pct",
}


_UNIT_SUFFIX = re.compile(r"\((?:万元|万|元|%|件|笔|人|个)\)", re.I)


def _norm(s) -> str:
    """列名规范化：去空白/去单位后缀/统一括号/小写，便于别名匹配。"""
    t = str(s).strip().replace("\u3000", " ")
    t = re.sub(r"\s+", "", t)
    t = t.replace("（", "(").replace("）", ")").replace("％", "%")
    t = _UNIT_SUFFIX.sub("", t)      # 累计保费(万元) -> 累计保费
    return t.lower()


_ALIAS_MAP = {_norm(k): v for k, v in COLUMN_ALIASES.items()}
for _c in REQUIRED_COLUMNS:
    _ALIAS_MAP[_norm(_c)] = _c


class DataFormatError(ValueError):
    """输入数据不符合标准格式。"""


def standardize_columns(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """把中文/异名列重命名为标准列，返回 (df, 实际生效的映射)。"""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    rename, used = {}, {}
    existing = set(df.columns)
    for c in df.columns:
        target = _ALIAS_MAP.get(_norm(c))
        if target and c != target and target not in existing:
            rename[c] = target
            used[c] = target
            existing.add(target)
    if rename:
        df = df.rename(columns=rename)
    return df, used


def normalize_month(v) -> Optional[str]:
    """把 202609 / 2026-09 / 2026年9月 / Timestamp 统一成 YYYY-MM。"""
    if v is None or (not isinstance(v, (list, tuple)) and pd.isna(v)):
        return None
    if isinstance(v, (_dt.datetime, _dt.date, pd.Timestamp)):
        return f"{v.year:04d}-{v.month:02d}"
    s = str(v).strip()
    m = re.match(r"^(\d{4})\s*[-/.年]?\s*(\d{1,2})", s)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    return s or None


def month_tag(month: str) -> str:
    return str(month or "").replace("-", "").replace("/", "")[:6] or "report"


def is_all(code) -> bool:
    return str(code).strip().upper() == ALL_COMPANY


@dataclass
class MarketData:
    """标准化后的市场数据容器。"""
    df: pd.DataFrame
    report_month: str
    source_path: str
    sheet_name: str = ""
    mode: str = "long"                       # long / wide / wide_mapped
    warnings: list = field(default_factory=list)
    aliases: dict = field(default_factory=dict)

    # ---- 便捷视图 ----
    def province(self) -> pd.DataFrame:
        return self.df[self.df["data_grain"] == "province_by_company"].copy()

    def city(self) -> pd.DataFrame:
        return self.df[self.df["data_grain"] == "city_by_company"].copy()

    def by_category(self, category: str) -> pd.DataFrame:
        return self.df[self.df["category"] == category].copy()

    @property
    def categories(self) -> list:
        return list(dict.fromkeys(
            str(x).strip() for x in self.df["category"].dropna().tolist() if str(x).strip()
        ))

    @property
    def cities(self) -> list:
        c = self.city()
        return list(dict.fromkeys(
            str(x).strip() for x in c["region"].dropna().tolist() if str(x).strip()
        ))

    def companies(self) -> pd.DataFrame:
        d = self.df[~self.df["company_code"].apply(is_all)]
        return (d[["company_code", "company_name"]]
                .drop_duplicates("company_code")
                .reset_index(drop=True))

    @property
    def company_count(self) -> int:
        return len(self.companies())

    def brief(self) -> dict:
        return {
            "报告期": self.report_month,
            "数据行数": int(len(self.df)),
            "地市数": len(self.cities),
            "主体数": self.company_count,
            "险种类别": self.categories,
            "来源工作表": self.sheet_name,
            "识别格式": {
                "long": "标准长表", "wide_mapped": "宽表（自动逆透视）",
                "c1_long": "C1 分险种行业表", "c1_wide": "C1 汇总宽表",
                "c1_raw": "原始多级表头月报",
            }.get(self.mode, self.mode),
        }


def _looks_like_wide(df: pd.DataFrame) -> bool:
    cols = {str(c).strip().lower() for c in df.columns}
    hints = ("motor_total_premium_cumulative", "agri_total_premium_cumulative",
             "nonmotor_total_premium_cumulative", "total_premium_cumulative")
    return sum(1 for h in hints if h in cols) >= 2


def detect_sheet(path: str, sheet_name: Optional[str] = None) -> tuple[str, str]:
    """自动找到可用工作表，返回 (sheet 名, 模式 long/wide)。"""
    if not os.path.exists(path):
        raise FileNotFoundError(f"输入文件不存在: {path}")
    xls = pd.ExcelFile(path)
    if sheet_name:
        if sheet_name not in xls.sheet_names:
            raise DataFormatError(
                f"未找到 sheet '{sheet_name}'。现有 sheet：{xls.sheet_names}")
        candidates = [sheet_name]
    else:
        candidates = xls.sheet_names

    tried = []
    for s in candidates:
        try:
            head = pd.read_excel(path, sheet_name=s, nrows=6)
        except Exception as exc:                       # noqa: BLE001
            tried.append(f"{s}: 读取失败({exc})")
            continue
        std, _ = standardize_columns(head)
        if all(c in std.columns for c in REQUIRED_COLUMNS):
            return s, "long"
        if _looks_like_wide(head):
            return s, "wide"
        tried.append(f"{s}: 列 {list(head.columns)[:6]} ...")

    raise DataFormatError(
        "未识别到可用的数据表。\n"
        "需要：① 标准长表（12 列，见「下载输入模板」）；"
        "或 ② 宽表（含 motor_/agri_/nonmotor_/total_ 指标列）。\n"
        f"已检查的工作表：{xls.sheet_names}\n"
        + ("\n".join(tried[:5]))
    )


def load_market_data(path: str, sheet_name: Optional[str] = None,
                     month: Optional[str] = None) -> MarketData:
    """读取并校验 Excel，返回标准 MarketData。sheet_name=None 时自动探测。"""
    s, mode = detect_sheet(path, sheet_name)
    df = pd.read_excel(path, sheet_name=s)
    df, aliases = standardize_columns(df)

    if mode == "wide":
        from .adapter import wide_to_long
        df = wide_to_long(df, month=month)
        mode = "wide_mapped"

    # 丢掉 Excel 常见的空列 / 全空行
    df = df.dropna(axis=1, how="all")
    df = df.loc[:, [c for c in df.columns if not str(c).startswith("Unnamed")]]
    df = df.dropna(how="all").reset_index(drop=True)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise DataFormatError(
            "缺少必需列：" + ", ".join(missing) +
            "\n实际列：" + ", ".join(str(c) for c in df.columns.tolist()) +
            "\n请下载「标准输入模板」按格式整理后重试。"
        )

    for col in NUMERIC_COLUMNS:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    for col in TEXT_COLUMNS:
        df[col] = df[col].astype(object).where(df[col].notna(), None)
        df[col] = df[col].map(lambda v: str(v).strip() if v is not None else None)

    # report_month 统一
    df["report_month"] = df["report_month"].map(normalize_month)
    if month:
        df["report_month"] = normalize_month(month)
    months = [m for m in df["report_month"].dropna().unique().tolist() if m]
    if not months:
        raise DataFormatError("report_month（报告期）列全部为空，无法生成报告。")
    report_month = str(months[0])

    # 粒度 / 公司代码规范化
    df["data_grain"] = df["data_grain"].map(
        lambda v: "province_by_company" if v and "province" in str(v).lower()
        else ("city_by_company" if v and ("city" in str(v).lower() or "地市" in str(v))
              else v))
    df.loc[df["data_grain"] == "province_by_company", "region"] = None
    df["company_code"] = df["company_code"].map(
        lambda v: ALL_COMPANY if v and is_all(v) else v)

    warnings = []
    if len(months) > 1:
        warnings.append(f"检测到多个报告期 {months[:5]}，仅按首个 {report_month} 出报告；建议按期分开导入。")
    if mode == "wide_mapped":
        warnings.append("输入为宽表，已自动逆透视为标准长表（按险种类别展开）。")
    elif aliases:
        warnings.append("已自动识别中文/异名列：" +
                        "、".join(f"{k}→{v}" for k, v in list(aliases.items())[:8]))

    # ALL 行覆盖检查：份额分母的基础
    key = ["data_grain", "region", "category"]
    grp = df.groupby(key, dropna=False)
    missing_all = 0
    for _, g in grp:
        if not g["company_code"].apply(is_all).any():
            missing_all += 1
    if missing_all:
        warnings.append(
            f"有 {missing_all} 个（粒度/地市/险种）组合缺少 company_code=ALL 的合计行，"
            "这些组合的行业总量、份额与排名将显示为空。")
    if df["premium_cumulative"].notna().sum() == 0:
        warnings.append("累计保费列没有任何有效数值，报告将基本为空，请检查数据。")

    return MarketData(df=df, report_month=report_month, source_path=path,
                      sheet_name=s, mode=mode, warnings=warnings, aliases=aliases)


def resolve_input(input_path: Optional[str], default_dir: str) -> str:
    """解析输入文件：显式路径优先，否则取默认目录下唯一的 .xlsx。"""
    if input_path:
        return input_path
    if not os.path.isdir(default_dir):
        raise FileNotFoundError(f"默认输入目录不存在: {default_dir}")
    cand = [f for f in os.listdir(default_dir)
            if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$")]
    if not cand:
        raise FileNotFoundError(
            f"目录 {default_dir} 下没有 .xlsx 文件。请放入标准数据表，或用 --input 指定路径。")
    if len(cand) > 1:
        raise DataFormatError(
            f"目录 {default_dir} 下有多个 .xlsx，请用 --input 指定：{cand}")
    return os.path.join(default_dir, cand[0])
