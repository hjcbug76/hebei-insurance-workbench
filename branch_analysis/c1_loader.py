# -*- coding: utf-8 -*-
"""C1 细表适配器：把「分险种明细」类 Excel 转成两层标准数据。

识别完全依据**列名特征**，不看文件名、不看 sheet 名：
  1. C 类行业表（27 列长表）：product_name / product_level / premium_cumulative ...
     —— 如 C_车险行业表 / C_农险行业表 / C_非农非车行业表
  2. B_汇总大表 / A_逐sheet留档（320+ 列宽表）：total_* / motor_* / agri_* / nonmotor_*
  3. 原始 14-sheet 月报（4 级嵌套表头，320 列）：按 r2/r3/r4 完整还原险种层级、粒度与指标
  4. 上述混合工作簿（如「XX月报_转换结果.xlsx」）：自动挑出可用的表

输出两层：
  - detail   子险种明细层（供安责险专题 / 非农非车子险种竞争分析）
  - standard 四大类标准长表（12 标准列，供原有 8 张分表报告）

层级口径（关键）：
  - record_type='合计' 或 company_name='合计' → company_code='ALL'，作为分母
  - product_level=1 为大类父级，2/3 为子项；父级与子项**不相加**，避免重复计算
  - city_total 粒度转为 city_by_company 的 ALL 行
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from typing import Optional

import pandas as pd

from .loader import (REQUIRED_COLUMNS, MarketData, ALL_COMPANY,
                     DataFormatError, normalize_month)

# ---------------------------------------------------------------- 公司代码映射
# 内置河北省 45 家主体（来自 hb_pf_dim_company），EXE 无需外部维表文件
COMPANY_CODES = {
    "中华联合财产保险股份有限公司河北分公司": "C001",
    "中国人寿财产保险股份有限公司河北省分公司": "C002",
    "中国人民财产保险股份有限公司河北省分公司": "C003",
    "中国出口信用保险公司河北分公司": "C004",
    "中国大地财产保险股份有限公司河北分公司": "C005",
    "中国太平洋财产保险股份有限公司河北分公司": "C006",
    "中国平安财产保险股份有限公司河北分公司": "C007",
    "中煤财产保险股份有限公司河北分公司": "C008",
    "中路财产保险股份有限公司河北分公司": "C009",
    "中银保险有限公司河北分公司": "C010",
    "亚太财产保险有限公司河北分公司": "C011",
    "众安在线财产保险股份有限公司河北分公司": "C012",
    "众诚汽车保险股份有限公司河北分公司": "C013",
    "利宝保险有限公司石家庄中心支公司": "C014",
    "华农财产保险股份有限公司河北省分公司": "C015",
    "华安财产保险股份有限公司河北分公司": "C016",
    "华泰财产保险有限公司河北省分公司": "C017",
    "合众财产保险股份有限公司河北分公司": "C018",
    "国任财产保险股份有限公司河北分公司": "C019",
    "大家财产保险有限责任公司河北分公司": "C020",
    "太平财产保险有限公司河北分公司": "C021",
    "安华农业保险股份有限公司河北分公司": "C022",
    "安盛天平财产保险有限公司河北分公司": "C023",
    "安盟财产保险有限公司石家庄中心支公司": "C024",
    "安诚财产保险股份有限公司河北分公司": "C025",
    "富德财产保险股份有限公司河北分公司": "C026",
    "建信财产保险有限公司河北分公司": "C027",
    "恒邦财产保险股份有限公司河北分公司": "C028",
    "永安财产保险股份有限公司河北分公司": "C029",
    "永诚财产保险股份有限公司河北分公司": "C030",
    "泰山财产保险股份有限公司河北分公司": "C031",
    "泰康在线财产保险股份有限公司河北服务中心": "C032",
    "渤海财产保险股份有限公司河北分公司": "C033",
    "燕赵财产保险股份有限公司河北分公司": "C034",
    "珠峰财产保险股份有限公司石家庄中心支公司": "C035",
    "申能财产保险股份有限公司河北省分公司": "C036",
    "紫金财产保险股份有限公司河北分公司": "C037",
    "英大泰和财产保险股份有限公司河北分公司": "C038",
    "都邦财产保险股份有限公司河北分公司": "C039",
    "鑫安汽车保险股份有限公司唐山中心支公司": "C040",
    "锦泰财产保险股份有限公司河北分公司": "C041",
    "长江财产保险股份有限公司石家庄中支": "C042",
    "阳光财产保险股份有限公司河北省分公司": "C043",
    "黄河财产保险股份有限公司石家庄中心支公司": "C044",
    "鼎和财产保险股份有限公司河北分公司": "C045",
}
CODE_TO_SHORT = {
    "C001": "中华联合", "C002": "国寿财险", "C003": "人保财险", "C004": "中国信保",
    "C005": "大地财险", "C006": "太保财险", "C007": "平安产险", "C021": "太平财险",
    "C022": "安华农险", "C034": "燕赵财险", "C043": "阳光财险",
}
# 名称兜底关键字（新主体 / 名称略有差异时）
NAME_HINTS = [
    ("中国人寿", "C002"), ("人保", "C003"), ("平安", "C007"), ("太平洋", "C006"),
    ("中华联合", "C001"), ("太平财险", "C021"), ("大地", "C005"), ("阳光", "C043"),
    ("燕赵", "C034"), ("安华", "C022"), ("出口信用", "C004"),
]

# 宽表 slug -> 中文险种名（B/A 表 326 列）
SLUG_PRODUCT = {
    "safety_liability": "责任险-安全责任险",
    "employer_liability": "责任险-雇主责任险",
    "public_liability": "责任险-公众责任险",
    "school_liability": "责任险-校方责任险",
    "medical_liability": "医疗责任险",
    "environment_liability": "环境责任险",
    "other_liability": "责任险-其他责任险",
    "enterprise_property": "企财险", "home_property": "家财险",
    "cargo": "货运险", "ship": "船舶险", "engineering": "工程险",
    "liability": "责任险", "short_term_accident": "短期意外险",
    "short_term_health": "短期健康险", "credit": "信用保险",
    "guarantee": "保证保险", "special_risk": "特殊风险含其他险种",
    "internet_health": "短期健康险-互联网健康险",
    "policy_health": "短期健康险-政策性健康险",
    "commercial_health": "短期健康险-商业性健康险",
    "financing_guarantee": "融资性保证保险",
    "nonfinancing_guarantee": "非融资性保证保险",
}
METRIC_SUFFIX = {
    "premium_current": "premium_current", "premium_cumulative": "premium_cumulative",
    "yoy_pct": "yoy_pct", "claim_amount": "claim_amount",
    "claim_cumulative": "claim_amount", "settled_amount": "claim_amount",
    "simple_loss_ratio_pct": "loss_ratio_pct", "loss_ratio_pct": "loss_ratio_pct",
    "premium_income": "premium_current", "market_share_pct": "market_share_pct",
}
DETAIL_COLS = [
    "report_month", "data_grain", "region", "company_code", "company_name",
    "record_type", "product_category", "product_name", "product_parent",
    "product_level", "premium_current", "premium_cumulative", "yoy_pct",
    "market_share_pct", "claim_amount", "loss_ratio_pct",
]
C_LONG_MARKERS = {"product_name", "product_level", "premium_cumulative"}
C_LONG_RENAME = {
    "simple_loss_ratio_pct": "loss_ratio_pct",
    "premium_cumulative": "premium_cumulative",
}


def company_code(name) -> str:
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return "UNKNOWN"
    s = str(name).strip()
    if not s or s in ("合计", "合计（全部公司）", "全省", "全市合计", "-"):
        return ALL_COMPANY
    if s in COMPANY_CODES:
        return COMPANY_CODES[s]
    for k, v in NAME_HINTS:
        if k in s:
            return v
    return "UNKNOWN"


def short_name(code: str, full: str = "") -> str:
    return CODE_TO_SHORT.get(code, (str(full)[:12] if full else str(code)))


@dataclass
class C1Data:
    detail: pd.DataFrame                 # 子险种明细层
    standard: pd.DataFrame               # 四大类标准长表
    source_kind: str = "c1_long"
    sheets: list = field(default_factory=list)
    report_month: str = ""
    warnings: list = field(default_factory=list)
    source_path: str = ""

    @property
    def has_subproducts(self) -> bool:
        return bool(len(self.detail) and self.detail["product_name"].nunique() > 4)

    @property
    def has_anza(self) -> bool:
        return bool(len(self.detail) and self.detail["product_name"].astype(str)
                    .str.contains("安全责任险|安责险|安全生产责任", na=False).any())

    def market_data(self) -> MarketData:
        return MarketData(
            df=self.standard.copy(), report_month=self.report_month,
            source_path=self.source_path,
            sheet_name="、".join(self.sheets[:6]), mode=self.source_kind,
            warnings=list(self.warnings),
        )

    def brief(self) -> dict:
        return {
            "识别格式": {"c1_long": "C1 分险种行业表", "c1_wide": "C1 汇总宽表",
                        "c1_raw": "原始多级表头月报"}.get(self.source_kind, self.source_kind),
            "使用工作表": self.sheets[:8],
            "子险种明细行": int(len(self.detail)),
            "子险种数": int(self.detail["product_name"].nunique()) if len(self.detail) else 0,
            "含安责险": self.has_anza,
            "大类标准行": int(len(self.standard)),
        }


# ---------------------------------------------------------------- 识别
def _cols_of(path: str, sheet: str) -> list:
    head = pd.read_excel(path, sheet_name=sheet, nrows=3)
    return [str(c).strip() for c in head.columns]


def detect_c1(path: str) -> dict | None:
    """扫描所有工作表，返回 C1 结构信息；非 C1 返回 None。"""
    if not os.path.exists(path):
        return None
    try:
        xls = pd.ExcelFile(path)
    except Exception:                                     # noqa: BLE001
        return None
    info = {"long": [], "wide": [], "raw": [], "all": xls.sheet_names}
    for s in xls.sheet_names:
        try:
            cols = _cols_of(path, s)
        except Exception:                                 # noqa: BLE001
            continue
        cset = set(cols)
        if C_LONG_MARKERS.issubset(cset) and "company_name" in cset:
            info["long"].append(s)
        elif ("total_premium_cumulative" in cset and len(cols) >= 100 and
              sum(1 for c in cols if c.startswith(("nonmotor_", "motor_", "agri_"))) >= 15):
            # 列数门槛用于区分「四大类宽表(26 列)」与「C1 汇总宽表(320+ 列)」
            info["wide"].append(s)
        else:
            # 多级表头：第一行像标题、列名大量 Unnamed
            unnamed = sum(1 for c in cols if c.startswith("Unnamed"))
            if unnamed >= len(cols) * 0.5 and len(cols) > 20:
                info["raw"].append(s)
    if info["long"] or info["wide"] or len(info["raw"]) >= 5:
        return info
    return None


# ---------------------------------------------------------------- C 类长表
def _load_long(path: str, sheets: list, month: str | None) -> tuple[pd.DataFrame, str, list]:
    frames, warnings = [], []
    for s in sheets:
        d = pd.read_excel(path, sheet_name=s)
        d.columns = [str(c).strip() for c in d.columns]
        if "loss_ratio_pct" not in d.columns and "simple_loss_ratio_pct" in d.columns:
            d = d.rename(columns={"simple_loss_ratio_pct": "loss_ratio_pct"})
        # 每张 C 表的大类名
        cat = ("车险" if "车险" in s else "农险" if "农险" in s or "农业" in s
               else "非农非车险" if "非农" in s or "非车" in s else "未分类")
        if "product_category" not in d.columns:
            d["product_category"] = cat
        d["_sheet_category"] = cat
        frames.append(d)
    df = pd.concat(frames, ignore_index=True)
    for c in ("product_parent", "record_type", "region", "company_name"):
        if c not in df.columns:
            df[c] = None
    df["report_month"] = month or (normalize_month(df["report_month"].iloc[0])
                                   if "report_month" in df.columns else None)
    out = pd.DataFrame({
        "report_month": df.get("report_month"),
        "data_grain": df.get("data_grain"),
        "region": df["region"],
        "company_code": df["company_name"].map(company_code),
        "company_name": df["company_name"],
        "record_type": df["record_type"],
        "product_category": df["product_category"],
        "product_name": df["product_name"],
        "product_parent": df["product_parent"],
        "product_level": pd.to_numeric(df.get("product_level"), errors="coerce"),
    })
    for src, dst in (("premium_current", "premium_current"),
                     ("premium_cumulative", "premium_cumulative"),
                     ("yoy_pct", "yoy_pct"), ("market_share_pct", "market_share_pct"),
                     ("claim_amount", "claim_amount"), ("loss_ratio_pct", "loss_ratio_pct"),
                     ("premium_income", "premium_current")):
        if src in df.columns and dst not in out.columns:
            out[dst] = pd.to_numeric(df[src], errors="coerce")
        elif dst not in out.columns:
            out[dst] = None
    # 合计行统一 ALL；city_total（地市汇总表）没有公司维度，整粒度都是地市合计
    out.loc[out["data_grain"].astype(str).str.strip() == "city_total", "company_code"] = ALL_COMPANY
    out.loc[out["record_type"].astype(str).str.contains("合计", na=False), "company_code"] = ALL_COMPANY
    out.loc[out["company_name"].astype(str).str.strip().isin(["合计", "合计（全部公司）"]),
            "company_code"] = ALL_COMPANY
    warnings.append("已按 product_level 保留险种层级：父级(1)与子项(2/3)不相加；"
                    "汇总时只取父级或只取子项。")
    rmonth = (normalize_month(out["report_month"].dropna().iloc[0])
              if out["report_month"].notna().any() else "")
    out["report_month"] = month or rmonth or None
    return out[DETAIL_COLS], (month or rmonth or ""), warnings


# ---------------------------------------------------------------- B/A 宽表
def _load_wide(path: str, sheets: list, month: str | None) -> tuple[pd.DataFrame, str, list]:
    frames = []
    for s in sheets[:3]:                                  # 多张 A 表列结构相同，取前 3 张足够
        d = pd.read_excel(path, sheet_name=s)
        d.columns = [str(c).strip() for c in d.columns]
        d["_source_sheet"] = s
        frames.append(d)
    df = pd.concat(frames, ignore_index=True)
    dim = {c: df[c] if c in df.columns else None for c in
           ("report_month", "data_grain", "region", "company_name", "record_type")}
    if dim["report_month"] is None:
        dim["report_month"] = pd.Series([month] * len(df))
    if dim["data_grain"] is None:
        # A 表无 data_grain：按 sheet 名/region 推断
        dim["data_grain"] = df["_source_sheet"].map(
            lambda s: "province_by_company" if "公司" in str(s) else "city_total")
    rows = []
    for col in df.columns:
        if not col.startswith(("nonmotor_", "motor_", "agri_", "total_")):
            continue
        parts = col.split("_")
        matched = None
        for n in range(len(parts) - 1, 1, -1):
            key = "_".join(parts[1:n])
            if key in METRIC_SUFFIX or parts[-1] in METRIC_SUFFIX:
                matched = (key, parts[-1] if parts[-1] in METRIC_SUFFIX else "_".join(parts[n-1:]))
                break
        # 更直接：逐个已知 slug 匹配前缀
        slug, metric = None, None
        for sg in sorted(SLUG_PRODUCT, key=len, reverse=True):
            prefix = col.split("_")[0] + "_" + sg + "_"
            if col.startswith(prefix):
                rest = col[len(prefix):]
                if rest in METRIC_SUFFIX:
                    slug, metric = sg, METRIC_SUFFIX[rest]
                    break
        if slug is None or metric is None:
            continue
        cat = ("车险" if col.startswith("motor_") else
               "农险" if col.startswith("agri_") else "非农非车险")
        parent = "责任险" if "liability" in slug and "责任" in SLUG_PRODUCT[slug] else (
            "短期健康险" if "health" in slug else "保证保险" if "guarantee" in slug else cat)
        level = 2 if slug in ("liability", "short_term_health", "guarantee") else 3
        rows.append(pd.DataFrame({
            "report_month": month or normalize_month(dim["report_month"].iloc[0])
                            if dim["report_month"] is not None else month,
            "data_grain": dim["data_grain"],
            "region": dim["region"],
            "company_code": dim["company_name"].map(company_code)
                            if dim["company_name"] is not None else ALL_COMPANY,
            "company_name": dim["company_name"],
            "record_type": dim["record_type"],
            "product_category": cat,
            "product_name": SLUG_PRODUCT[slug],
            "product_parent": parent,
            "product_level": level,
            "premium_current": pd.to_numeric(df[col], errors="coerce") if metric == "premium_current" else None,
            "premium_cumulative": pd.to_numeric(df[col], errors="coerce") if metric == "premium_cumulative" else None,
            "yoy_pct": pd.to_numeric(df[col], errors="coerce") if metric == "yoy_pct" else None,
            "market_share_pct": pd.to_numeric(df[col], errors="coerce") if metric == "market_share_pct" else None,
            "claim_amount": pd.to_numeric(df[col], errors="coerce") if metric == "claim_amount" else None,
            "loss_ratio_pct": pd.to_numeric(df[col], errors="coerce") if metric == "loss_ratio_pct" else None,
        }))
    if not rows:
        return pd.DataFrame(columns=DETAIL_COLS), month or "", ["宽表未识别出可解析的险种指标列。"]
    out = pd.concat(rows, ignore_index=True)
    # 按维度 + 险种聚合（不同列拆出的指标合并到一行）
    keys = [c for c in DETAIL_COLS if c not in
            ("premium_current", "premium_cumulative", "yoy_pct", "market_share_pct",
             "claim_amount", "loss_ratio_pct")]
    out = out.groupby(keys, dropna=False, as_index=False).max(numeric_only=True)
    out.loc[out["record_type"].astype(str).str.contains("合计", na=False), "company_code"] = ALL_COMPANY
    return out[DETAIL_COLS], month or "", [
        "输入为 C1 汇总宽表，已按列名前缀逆透视出子险种明细；部分层级字段为推断值。"]


# ---------------------------------------------------------------- 原始多级表头
# 原始月报标准版式（14 张 sheet / 320 列 / 4 级嵌套表头）：
#   r1 标题 | r2 一级分组(合并单元格) | r3 指标名或二级险种名(合并) | r4 三级指标名
#   r5+ 数据（第一列为公司名称 / 地区）
_RAW_METRIC = {
    "本期保费": "premium_current",
    "累计保费": "premium_cumulative",
    "同比": "yoy_pct",
    "市场份额": "market_share_pct",
    "累计赔款": "claim_amount",
    "赔款金额": "claim_amount",
    "简单赔付率": "loss_ratio_pct",
    # 保证保险 3 个子项用的是另一套指标名；「保费收入」在转换结果里单列，
    # 不计入累计保费，避免父子差异核对口径被改变
    "保费收入": "premium_current",
    "已决赔款": "claim_amount",
    "赔款支出": "claim_amount",
}
_LEVEL1_CAT = {"车险业务合计": "车险", "农业险": "农险", "非农非车险合计": "非农非车"}
_CAR_SUB = {"车险业务交强险": "车险业务合计", "车险业务商业险": "车险业务合计"}
_AGRI_CROSS = ("种植业", "养殖业", "林业", "渔业")
_NM_LEVEL2 = {"企财险", "家财险", "货运险", "船舶险", "工程险", "责任险",
              "短期意外险", "短期健康险", "信用保险", "保证保险", "特殊风险含其他险种"}


def _nm_parent(name: str) -> str:
    """非农非车三级子项 → 二级父险种。"""
    if name.startswith("责任险-") or name in ("医疗责任险", "环境责任险"):
        return "责任险"
    if name.startswith("短期健康险-"):
        return "短期健康险"
    if "保证" in name:
        return "保证保险"
    if name.startswith("家财险"):
        return "家财险"
    return "非农非车险合计"


def _raw_product(group: str, h3: str, h4: str):
    """把 (一级分组, 二级, 三级) 表头还原成 (险种, 层级, 父级, 大类, 指标列)。"""
    g, a, b = group.strip(), h3.strip(), h4.strip()
    if a in _RAW_METRIC:
        # 情形 A：二级行是标准指标名（一级分组即险种）
        metric = _RAW_METRIC[a]
        if b:
            # 农险「累计保费 × 种植/养殖/林业/渔业」交叉列 → 独立的二级子项
            if b in _AGRI_CROSS and g == "农业险":
                return (b, 2, "农业险", "农险", metric)
            return None                       # 其他交叉/细分列，不重复计入
        if g == "总计":
            return None                       # 全险种由 _to_standard 用三大类相加生成
        if g in _LEVEL1_CAT:
            return (g, 1, None, _LEVEL1_CAT[g], metric)
        if g in _CAR_SUB:
            return (g, 2, _CAR_SUB[g], "车险", metric)
        return None
    if b in _RAW_METRIC:
        # 情形 B：二级行是险种名，三级行才是标准指标名
        metric = _RAW_METRIC[b]
        if g.startswith("农业保险-"):
            return (f"{g}（{a}）", 2, "农业险", "农险", metric)
        if g in ("非农非车险", "非农非车险合计") and a:
            if a in _NM_LEVEL2:
                return (a, 2, "非农非车险合计", "非农非车", metric)
            return (a, 3, _nm_parent(a), "非农非车", metric)
    return None


def _raw_num(v):
    if v is None or v == "":
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        try:
            return float(str(v).replace(",", "").strip())
        except (TypeError, ValueError):
            return None


def _ffill(row, ncol: int) -> list:
    """合并单元格的横向还原：空单元格取左侧最近的非空值。"""
    out, last = [], ""
    for j in range(ncol):
        v = row[j] if j < len(row) else None
        t = "" if v is None else str(v).strip()
        if t in ("", "nan", "None"):
            t = ""
        if t:
            last = t
        out.append(last)
    return out


def _raw_month(path: str, month: str | None) -> str:
    """原始月报表内不含报告期：优先参数，其次从文件名中的 YYYYMM 提取。"""
    if month:
        return normalize_month(month)
    m = re.search(r"(20\d{2})[-_年]?(\d{1,2})", os.path.basename(path))
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return f"{y:04d}-{mo:02d}"
    return ""


def _load_raw(path: str, sheets: list, month: str | None) -> tuple[pd.DataFrame, str, list]:
    """解析原始 4 级嵌套表头月报，输出与 C 类长表等价的子险种明细。"""
    try:
        from openpyxl import load_workbook
    except ImportError:                                   # noqa: BLE001
        raise DataFormatError("解析多级表头需要 openpyxl，请先安装。")

    rmonth = _raw_month(path, month)
    wb = load_workbook(path, read_only=True, data_only=True)
    frames: list[dict] = []
    used: list[str] = []
    for s in sheets[:20]:
        if s not in wb.sheetnames:
            continue
        ws = wb[s]
        # 关键修复：部分导出工具把 <dimension> 写成表头行数（本例为 4），
        # read_only 模式下 ws.max_row 只返回表头行数，数据区一行都读不到。
        # reset_dimensions() 让迭代器按 XML 实际内容读取全部行。
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        if len(rows) < 4:
            continue
        ncol = max(len(r) for r in rows)

        # 1) 定位维度表头行（第一列为「公司名称」/「地区」）
        dim_idx = None
        for i, r in enumerate(rows[:8]):
            head = str(r[0]).strip() if r and r[0] is not None else ""
            if head in ("公司名称", "地区", "机构名称"):
                dim_idx = i
                break
        if dim_idx is None or dim_idx + 1 >= len(rows):
            continue
        dim_head = str(rows[dim_idx][0]).strip()
        h3_idx, h4_idx = dim_idx + 1, dim_idx + 2
        h4row = rows[h4_idx] if h4_idx < len(rows) else []
        has_h4 = any(str(v).strip() in _RAW_METRIC for v in h4row if v is not None)
        group = _ffill(rows[dim_idx], ncol)
        h3 = _ffill(rows[h3_idx], ncol)
        h4 = (["" if j >= len(h4row) or h4row[j] is None else str(h4row[j]).strip()
               for j in range(ncol)] if has_h4 else [""] * ncol)

        # 2) 列 → (险种, 层级, 父级, 大类, 指标)
        spec: dict = {}
        for j in range(1, ncol):
            p = _raw_product(group[j], h3[j], h4[j])
            if not p:
                continue
            name, level, parent, cat, metric = p
            e = spec.setdefault(name, {"level": level, "parent": parent,
                                       "cat": cat, "cols": {}})
            e["cols"].setdefault(metric, j)
        if not spec:
            continue

        # 3) 数据起始行：第一列非空且不是表头，第二列可转数值
        data_rows = []
        for i in range(h4_idx + 1, len(rows)):
            r = rows[i]
            if not r:
                continue
            first = str(r[0]).strip() if r[0] is not None else ""
            if not first or first in ("公司名称", "地区", "nan", "None"):
                continue
            if _raw_num(r[1] if len(r) > 1 else None) is None:
                continue
            data_rows.append(r)
        if not data_rows:
            continue

        # 4) sheet 语义 → 粒度 / 地区（主要依据第一列表头，sheet 名只用于取地市名）
        tail = s.split("-")[-1].strip()
        is_city_total = (dim_head == "地区")
        if is_city_total:
            grain, region0 = "city_total", None
        elif tail in ("公司", "全省", "省级", ""):
            grain, region0 = "province_by_company", "全省"
        else:
            grain, region0 = "city_by_company", tail

        nums = [[_raw_num(r[j] if j < len(r) else None) for j in range(ncol)]
                for r in data_rows]
        for r, vals in zip(data_rows, nums):
            first = str(r[0]).strip()
            if is_city_total:
                region = first
                cname, rectype, ccode = None, "合计", ALL_COMPANY
            else:
                region = region0
                is_total = first in ("合计", "全省", "总计", "合计（全部公司）")
                cname = first
                rectype = "合计" if is_total else "明细"
                ccode = ALL_COMPANY if is_total else company_code(first)
            for name, e in spec.items():
                rec = {
                    "report_month": rmonth or None, "data_grain": grain,
                    "region": region, "company_code": ccode,
                    "company_name": cname, "record_type": rectype,
                    "product_category": e["cat"], "product_name": name,
                    "product_parent": e["parent"], "product_level": e["level"],
                }
                for mcol, j in e["cols"].items():
                    rec[mcol] = vals[j]
                frames.append(rec)
        used.append(s)
    wb.close()

    if not frames:
        raise DataFormatError(
            "已识别为多级表头月报，但未能从表头还原出「累计保费 / 同比 / 赔付率」等指标列。\n"
            "请确认工作簿包含「公司名称 / 地区」维度行、险种分组行与指标行；\n"
            "也可使用已完成转换的结果文件（含 C_车险/C_农险/C_非农非车行业表），"
            "或下载「标准输入模板」整理后导入。")

    out = pd.DataFrame(frames, columns=DETAIL_COLS)
    keys = [c for c in DETAIL_COLS if c not in
            ("premium_current", "premium_cumulative", "yoy_pct", "market_share_pct",
             "claim_amount", "loss_ratio_pct")]
    out = out.groupby(keys, dropna=False, as_index=False).max(numeric_only=True)
    warns = [
        "原始月报已按 4 级嵌套表头还原：省级按主体 / 地市汇总 / 地市按主体三种粒度，"
        "product_level=1 为大类父级，父级与子项不相加。",
    ]
    if not month:
        warns.append(f"报告期取自文件名（{rmonth or '未识别'}）；"
                     "如需指定请在「报告期」输入或用 --month 参数。")
    return out[DETAIL_COLS], rmonth, warns


# ---------------------------------------------------------------- 四大类标准长表
def _to_standard(detail: pd.DataFrame, month: str) -> pd.DataFrame:
    """从子险种明细取 product_level=1 父级行，构造四大类标准长表。"""
    d = detail.copy()
    # 每张 C 表的 level=1 父级：车险业务合计 / 农业险 / 非农非车险合计
    lvl1 = d[d["product_level"] == 1].copy()
    if lvl1.empty:
        lvl1 = d[d["product_name"].astype(str).str.contains("合计|农业险", na=False)].copy()
    if lvl1.empty:
        return pd.DataFrame(columns=REQUIRED_COLUMNS)

    def cat_of(row):
        n = str(row.get("product_name", "")) + str(row.get("product_category", ""))
        if "车险" in n and "非农非车" not in n and "农业" not in n:
            return "车险"
        if "农" in n and "非农" not in n:
            return "农险"
        return "非农非车险"

    lvl1["category"] = lvl1.apply(cat_of, axis=1)
    lvl1["data_grain"] = lvl1["data_grain"].replace({"city_total": "city_by_company"})
    # 地市汇总表里的「全省」行本质上是省级口径，不能混进地市列表
    province_like = lvl1["region"].astype(str).str.strip().isin(["全省", "合计", "总计"])
    lvl1.loc[province_like, "data_grain"] = "province_by_company"
    lvl1.loc[lvl1["data_grain"] == "province_by_company", "region"] = None
    lvl1 = lvl1.drop_duplicates(["data_grain", "region", "company_code", "category"])

    std = pd.DataFrame({
        "report_month": month,
        "data_grain": lvl1["data_grain"],
        "region_code": None,
        "region": lvl1["region"],
        "company_code": lvl1["company_code"],
        "company_name": lvl1["company_name"],
        "category": lvl1["category"],
        "premium_cumulative": pd.to_numeric(lvl1["premium_cumulative"], errors="coerce"),
        "premium_current": pd.to_numeric(lvl1["premium_current"], errors="coerce"),
        "yoy_pct": pd.to_numeric(lvl1["yoy_pct"], errors="coerce"),
        "claim_amount": pd.to_numeric(lvl1["claim_amount"], errors="coerce"),
        "loss_ratio_pct": pd.to_numeric(lvl1["loss_ratio_pct"], errors="coerce"),
    })
    std = std[REQUIRED_COLUMNS]

    # 全险种 = 三大类按 (粒度, 地区, 主体) 相加（保留 ALL 行）
    parts = std[std["category"].isin(["车险", "农险", "非农非车险"])].copy()
    if len(parts):
        g = parts.groupby(["data_grain", "region", "company_code", "company_name"],
                          dropna=False, as_index=False).agg({
            "premium_cumulative": "sum", "premium_current": "sum",
            "claim_amount": "sum"})
        g["report_month"] = month
        g["region_code"] = None
        g["category"] = "全险种"
        g["yoy_pct"] = None
        g["loss_ratio_pct"] = (g["claim_amount"] / g["premium_cumulative"] * 100).round(2)
        std = pd.concat([std, g[REQUIRED_COLUMNS]], ignore_index=True)

    for c in ("report_month", "data_grain", "region", "company_code", "company_name", "category"):
        std[c] = std[c].astype(object).where(std[c].notna(), None)
    std["company_code"] = std["company_code"].map(lambda v: str(v).strip() if v is not None else None)
    return std.reset_index(drop=True)


# ---------------------------------------------------------------- 主入口
def load_c1(path: str, month: str | None = None,
            probe: bool = False) -> C1Data | dict:
    """加载 C1 细表。probe=True 时只返回结构探测信息（不读全量数据）。"""
    info = detect_c1(path)
    if info is None:
        return None
    if probe:
        return {
            "is_c1": True,
            "kind": ("c1_long" if info["long"] else "c1_wide" if info["wide"] else "c1_raw"),
            "sheets": {"long": info["long"], "wide": info["wide"], "raw": info["raw"][:15]},
            "all_sheets": info["all"][:25],
            "topics": ["anza", "nonmotor", "gap"],
        }

    if info["long"]:
        detail, rmonth, warns = _load_long(path, info["long"], month)
        kind, used = "c1_long", info["long"]
    elif info["wide"]:
        detail, rmonth, warns = _load_wide(path, info["wide"], month)
        kind, used = "c1_wide", info["wide"]
        rmonth = rmonth or (normalize_month(pd.read_excel(path, sheet_name=used[0],
                                                          nrows=1)["report_month"].iloc[0])
                            if "report_month" in pd.read_excel(path, sheet_name=used[0], nrows=1).columns
                            else month)
    else:
        detail, rmonth, warns = _load_raw(path, info["raw"], month)
        kind, used = "c1_raw", info["raw"]

    rmonth = month or rmonth or "未标注"
    standard = _to_standard(detail, rmonth)
    if standard.empty:
        raise DataFormatError(
            "C1 明细中找不到大类父级行（product_level=1 或名称含「合计」），无法生成大类报告。")
    if not (standard["company_code"] == ALL_COMPANY).any():
        warns.append("未识别到合计(ALL)行，份额与排名可能为空；请检查 record_type/company_name 列。")
    return C1Data(detail=detail, standard=standard, source_kind=kind,
                  sheets=used, report_month=rmonth, warnings=warns, source_path=path)
