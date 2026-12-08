# -*- coding: utf-8 -*-
"""通用规则执行器：把任意 Excel 按外置 JSON 规则转成程序内部的标准数据层。

规则来源：用户手写 / WorkBuddy 生成 / OpenAI 兼容智能体自动回包。
执行优先级高于内置识别，但内置 C1 解析器保持原样，互不影响。
"""
from __future__ import annotations

import hashlib
import os
import re

import pandas as pd
from openpyxl import load_workbook

from .c1_loader import (ALL_COMPANY, C1Data, DETAIL_COLS, _to_standard,
                        company_code)
from .loader import REQUIRED_COLUMNS, MarketData, normalize_month
from .schema_registry import _alias_tokens, norm_text

MAX_SHEETS = 20
MAX_ROWS = 200000
NUMERIC_FIELDS = ("premium_cumulative", "premium_current", "yoy_pct",
                  "market_share_pct", "claim_amount", "loss_ratio_pct",
                  "product_level")


def month_from_filename(path: str) -> str:
    name = os.path.basename(str(path))
    m = re.search(r"(20\d{2})[-_年]?(\d{1,2})(?:月)?", name)
    if m:
        return "%s-%02d" % (m.group(1), int(m.group(2)))
    m = re.search(r"(20\d{2})(\d{2})", name)
    if m and 1 <= int(m.group(2)) <= 12:
        return "%s-%s" % (m.group(1), m.group(2))
    return ""


def _month_hint(rows: list[list]) -> str:
    """从数据区扫出「2026-10 / 202610 / 2026年10月 / 日期单元格」这类报告期。

    某些版式把月份放在每行的一个普通列里（如“统计月份”），列名千奇百怪，
    与其要求用户补规则，不如直接从前几十行里认出来。
    """
    for row in rows[:30]:
        for v in row[:15]:
            if v is None:
                continue
            if hasattr(v, "year") and hasattr(v, "month"):
                try:
                    y, m = int(v.year), int(v.month)
                    if 2000 <= y <= 2100 and 1 <= m <= 12:
                        return "%04d-%02d" % (y, m)
                except Exception:                    # noqa: BLE001
                    continue
            s = str(v).strip()
            if not s or len(s) > 24:
                continue
            m = re.search(r"(20\d{2})\s*[-_/年.]\s*(\d{1,2})(?!\d)", s)
            if m and 1 <= int(m.group(2)) <= 12:
                return "%s-%02d" % (m.group(1), int(m.group(2)))
            m = re.fullmatch(r"(20\d{2})(\d{2})", s)
            if m and 1 <= int(m.group(2)) <= 12:
                return "%s-%s" % (m.group(1), m.group(2))
    return ""


def _stable_code(name: str) -> str:
    c = company_code(name)
    if c not in ("UNKNOWN", ALL_COMPANY):
        return c
    if str(name).strip() in ("", "nan", "None"):
        return "UNKNOWN"
    return "X" + hashlib.md5(str(name).strip().encode("utf-8")).hexdigest()[:6].upper()


def _sheet_grids(path: str) -> list[tuple[str, list[list]]]:
    """读出所有工作表的原始网格，兼容 .xlsx/.xlsm（openpyxl）与老 .xls（xlrd）。"""
    if str(path).lower().endswith(".xls"):
        import xlrd                                   # 老格式只能靠 xlrd
        bk = xlrd.open_workbook(path, on_demand=True)
        out = []
        try:
            for sh in bk.sheets():
                grid = []
                for r in range(min(sh.nrows, MAX_ROWS)):
                    row = [sh.cell_value(r, c) for c in range(sh.ncols)]
                    grid.append([None if (isinstance(v, str) and v.strip() == "") else v
                                 for v in row])
                out.append((str(sh.name), grid))
        finally:
            bk.release_resources()
        return out
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    try:
        for ws in wb.worksheets:
            try:
                ws.reset_dimensions()        # 规避 xlsx dimension 元数据写坏
            except Exception:                # noqa: BLE001
                pass
            grid = []
            for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if i > MAX_ROWS:
                    break
                grid.append(list(row))
            out.append((str(ws.title), grid))
    finally:
        wb.close()
    return out


def _read_sheets(path: str, schema: dict) -> list[dict]:
    """按规则读取工作表；返回 [{name, header, rows}]，header 为表头文本列表。"""
    inc = [str(x) for x in (schema.get("sheets", {}).get("include") or [])]
    exc = [str(x) for x in (schema.get("sheets", {}).get("exclude") or [])]
    hr = schema.get("header_row", 1)
    header_rows = hr if isinstance(hr, (list, tuple)) else [hr]
    header_rows = [max(1, int(x)) for x in header_rows]
    data_start = max(header_rows) + 1
    out = []
    for name, grid in _sheet_grids(path):
        if any(x and x in name for x in exc):
            continue
        if inc and not any(x and x in name for x in inc):
            continue
        if len(grid) < data_start:
            continue
        # 表头还原：空白单元格只在「与左侧同属一个上级分组」时继承左侧标签。
        # 直接向右 ffill 会把上一组最右列的文字（如「累计保费」）错填到新组的空白处；
        # C3 这种「非车非农合计」只写当期/累计、且没有合并单元格的表，尤其容易踩到。
        heads, filled_rows = [], []
        for r in header_rows:
            raw = grid[r - 1] if r - 1 < len(grid) else []
            row, last = [], ""
            for j in range(max(len(raw), 1)):
                v = raw[j] if j < len(raw) else None
                t = str(v).strip() if v is not None else ""
                if t:
                    row.append(t)
                    last = t
                    continue
                if last and j > 0:
                    here = tuple(fr[j] for fr in filled_rows if j < len(fr))
                    left = tuple(fr[j - 1] for fr in filled_rows if j - 1 < len(fr))
                    if here == left:
                        row.append(last)
                        continue
                row.append("")
            heads.append(row)
            filled_rows.append(row)
        ncol = max([len(h) for h in heads] +
                   [len(r) for r in grid[data_start - 1:][:50]] or [0])
        header = []
        for j in range(ncol):
            parts = []
            for h in heads:
                t = str(h[j]).strip() if j < len(h) else ""
                if t and (not parts or t != parts[-1]):
                    parts.append(t)
            header.append(" / ".join(parts))
        rows = [r + [None] * (ncol - len(r)) if len(r) < ncol else r[:ncol]
                for r in grid[data_start - 1:]]
        out.append({"name": name, "header": header, "rows": rows,
                    "month_hint": _month_hint(rows)})
        if len(out) >= MAX_SHEETS:
            break
    return out


def _resolve_columns(header: list[str], schema: dict) -> tuple[dict, dict]:
    """返回 (标准字段 → 列序号 或 特殊指令, 诊断信息)。"""
    texts = [norm_text(h) for h in header]
    resolved, diag = {}, {"mapped": {}, "missing": [], "constants": {}}
    for field, spec in schema.get("column_map", {}).items():
        found = None
        for typ, tok in _alias_tokens(field, spec):
            if typ == "const":
                found = ("const", tok)
                break
            if typ == "col":
                try:
                    found = int(tok)
                    break
                except ValueError:
                    continue
            if typ == "re":
                for j, t in enumerate(texts):
                    try:
                        if re.search(tok, t, re.I) or re.search(tok, str(header[j]), re.I):
                            found = j
                            break
                    except re.error:
                        pass
            else:
                for j, t in enumerate(texts):
                    if t and (tok in t or (len(tok) > 2 and t in tok)):
                        found = j
                        break
            if found is not None:
                break
        if found is None:
            diag["missing"].append(field)
            continue
        if isinstance(found, tuple) and found[0] == "const":
            diag["constants"][field] = found[1]
        else:
            resolved[field] = found
            diag["mapped"][field] = header[found] if 0 <= found < len(header) else str(found)
    return resolved, diag


def _value(row: list, idx: int | None, const: str | None = None):
    if const is not None:
        return const
    if idx is None or idx >= len(row):
        return None
    return row[idx]


def _match_column(header: list[str], spec) -> int | None:
    """把一个列定位写法解析成列序号（0 起）。

    支持：整数/数字字符串（1 起）、Excel 列字母（A/AB）、列表（按顺序尝试）、
    以及表头文本（精确 → 末尾段精确 → 包含），比较时忽略空格/标点。
    """
    texts = [norm_text(h) for h in header]
    specs = spec if isinstance(spec, (list, tuple)) else [spec]
    for s in specs:
        if s is None:
            continue
        if isinstance(s, int):
            return s - 1 if 1 <= s <= len(header) else None
        t = str(s).strip()
        if not t:
            continue
        if t.isdigit():
            i = int(t)
            return i - 1 if 1 <= i <= len(header) else None
        if re.fullmatch(r"[A-Za-z]{1,2}", t):
            idx = 0
            for ch in t.upper():
                idx = idx * 26 + (ord(ch) - 64)
            return idx - 1 if idx <= len(header) else None
        key = norm_text(t)
        if not key:
            continue
        for exact in (True, False):
            for j, h in enumerate(texts):
                if exact and h == key:
                    return j
                if (not exact) and key and key in h:
                    return j
    return None


def _wide_records(sheets: list[dict], schema: dict) -> tuple[list[dict], list[dict]]:
    """宽表 → 长表记录：一行原表按 category_columns 展开成多行（每个险种一行）。"""
    cats = schema.get("category_columns") or {}
    if not cats:
        raise ValueError("宽表规则缺少 category_columns（险种 → 列映射）。")
    flt = (schema.get("row_filter") or {}).get("exclude_contains") or {}
    records, diag_all = [], []
    for sh in sheets:
        header = sh["header"]
        cols, d = _resolve_columns(header, {"column_map": schema.get("column_map") or {}})
        d["sheet"] = sh["name"]
        d["header_sample"] = [h for h in header if h][:12]
        diag_all.append(d)
        consts = d["constants"]
        cat_cols = {}
        for cname, cs in cats.items():
            if isinstance(cs, str):
                cs = {"premium_cumulative": cs}
            cc = {k: _match_column(header, v) for k, v in (cs or {}).items()}
            if cc.get("premium_cumulative") is None:
                d["missing"].append("%s.累计列" % cname)
                continue
            cat_cols[cname] = cc
        fcols = {c: _match_column(header, c) for c in flt}
        for row in sh["rows"]:
            if all(v is None or str(v).strip() == "" for v in row[:8]):
                continue
            skip = False
            for col, idx in fcols.items():
                if idx is None:
                    continue
                cell = str(row[idx]).strip() if idx < len(row) and row[idx] is not None else ""
                if any(str(k) in cell for k in (flt.get(col) or [])):
                    skip = True
                    break
            if skip:
                continue
            base = {f: _value(row, cols.get(f), consts.get(f)) for f in
                    (schema.get("column_map") or {})}
            for cname, cc in cat_cols.items():
                cum = _value(row, cc.get("premium_cumulative"))
                cur = _value(row, cc.get("premium_current"))
                if (cum is None or str(cum).strip() == "") and \
                        (cur is None or str(cur).strip() == ""):
                    continue
                rec = dict(base)
                rec["category"] = cname
                rec["premium_cumulative"] = cum
                rec["premium_current"] = cur
                rec["_sheet"] = sh["name"]
                records.append(rec)
    return records, diag_all


def _wide_aggregate(raw: pd.DataFrame, schema: dict) -> pd.DataFrame:
    """宽表展开后的重复行合并：同一（地市/公司/险种）相加，再补一行省级汇总。"""
    keys = [k for k in ("region", "company_name", "category") if k in raw.columns]
    if not keys:
        return raw
    num = [c for c in ("premium_cumulative", "premium_current") if c in raw.columns]
    for c in num:
        raw[c] = pd.to_numeric(raw[c], errors="coerce")
    other = [c for c in raw.columns if c not in keys and c not in num]
    agg = {c: "sum" for c in num}
    agg.update({c: "first" for c in other})
    g = raw.groupby(keys, dropna=False, as_index=False).agg(agg)
    if "data_grain" in g.columns:
        g["data_grain"] = (g["data_grain"].fillna("").astype(str)
                           .replace({"": "city_by_company", "nan": "city_by_company"}))
    else:
        g["data_grain"] = "city_by_company"
    if schema.get("add_province", True) and "company_name" in g.columns:
        p = (g.groupby(["company_name", "category"], dropna=False, as_index=False)
              .agg({c: "sum" for c in num}))
        p["region"] = ""
        p["data_grain"] = "province_by_company"
        for c in ("region_code", "record_type", "yoy_pct", "market_share_pct"):
            if c in g.columns:
                p[c] = None
        g = pd.concat([g, p], ignore_index=True, sort=False)
    return g.reset_index(drop=True)


def build_from_schema(path: str, schema: dict, month: str | None = None
                      ) -> tuple[MarketData, C1Data | None, dict]:
    """按规则转换，返回 (标准数据, C1明细或None, 诊断)。"""
    sheets = _read_sheets(path, schema)
    if not sheets:
        raise ValueError("按规则未读到任何数据行（检查 header_row / sheets 过滤条件）。")
    if str(schema.get("kind") or "long") == "wide":
        records, diag_all = _wide_records(sheets, schema)
    else:
        records, diag_all = [], []
        for sh in sheets:
            cols, d = _resolve_columns(sh["header"], schema)
            d["sheet"] = sh["name"]
            d["header_sample"] = [h for h in sh["header"] if h][:12]
            diag_all.append(d)
            consts = d["constants"]
            for row in sh["rows"]:
                if all(v is None or str(v).strip() == "" for v in row[:8]):
                    continue
                rec = {}
                for f in set(list(schema.get("column_map", {}).keys())):
                    rec[f] = _value(row, cols.get(f), consts.get(f))
                rec["_sheet"] = sh["name"]
                records.append(rec)
    if not records:
        raise ValueError("按规则未解析出有效数据行。")
    raw = pd.DataFrame(records)
    if str(schema.get("kind") or "long") == "wide":
        raw = _wide_aggregate(raw, schema)
    if raw.empty:
        raise ValueError("按规则未解析出有效数据行。")

    # ---- 报告期 ----
    src = str(schema.get("month_source") or "auto")
    if month:
        rmonth = normalize_month(month)
    elif src == "const" and schema.get("month_const"):
        rmonth = normalize_month(schema["month_const"])
    elif src == "filename":
        rmonth = month_from_filename(path)
    elif "report_month" in raw.columns and raw["report_month"].notna().any():
        rmonth = normalize_month(raw["report_month"].dropna().iloc[0])
    else:
        hint = next((s.get("month_hint") for s in sheets if s.get("month_hint")), "")
        rmonth = (month_from_filename(path) or normalize_month(hint or "")
                  or normalize_month(month) or "未标注")

    # ---- 维度与指标标准化 ----
    markers = [str(x) for x in (schema.get("total_markers") or ["合计", "全省", "总计"])]
    cmap = schema.get("category_map") or {}

    def txt(v):
        return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()

    def is_total(*vals) -> bool:
        return any(any(m in txt(v) for m in markers) for v in vals)

    df = pd.DataFrame(index=raw.index)
    df["report_month"] = rmonth
    df["company_name"] = raw["company_name"].map(txt) if "company_name" in raw else ""
    cn = raw["company_code"].map(txt) if "company_code" in raw else None
    df["company_code"] = [c if c else _stable_code(n)
                          for c, n in zip(cn if cn is not None else [""] * len(raw),
                                          df["company_name"])]
    rectype = raw["record_type"].map(txt) if "record_type" in raw else ""
    grain = raw["data_grain"].map(txt) if "data_grain" in raw else ""
    region = raw["region"].map(txt) if "region" in raw else ""
    df["region"] = [None if (not r or is_total(r)) else r for r in region]
    if isinstance(grain, str) and not grain:
        grain = pd.Series(["city_by_company" if r else "province_by_company"
                           for r in df["region"]], index=raw.index)
    else:
        grain = grain.replace({"": "province_by_company", "city_total": "city_by_company"})
    df["data_grain"] = grain
    df["region_code"] = raw["region_code"].map(txt) if "region_code" in raw else None

    cat = raw["category"].map(txt) if "category" in raw else pd.Series([""] * len(raw))
    df["category"] = [cmap.get(c, c) or "未分类" for c in cat]
    for f in ("premium_cumulative", "premium_current", "yoy_pct",
              "market_share_pct", "claim_amount", "loss_ratio_pct"):
        df[f] = pd.to_numeric(raw[f], errors="coerce") if f in raw else None

    # 合计行统一 ALL（分母）
    mask = (df["data_grain"].astype(str) == "city_total")
    if isinstance(rectype, str) and not rectype:
        mask |= df["company_name"].map(lambda n: is_total(n))
    else:
        mask |= pd.Series([is_total(v) for v in rectype], index=raw.index)
    mask |= df["company_name"].map(lambda n: is_total(n))
    df.loc[mask, "company_code"] = ALL_COMPANY
    df.loc[df["data_grain"].astype(str) == "province_by_company", "region"] = None

    info = {"schema_id": schema.get("schema_id"), "sheets": [s["name"] for s in sheets],
            "rows": int(len(df)), "column_diag": diag_all, "report_month": rmonth}
    warnings = ["使用外置识别规则「%s」（%s）解析。" %
                (schema.get("name"), schema.get("schema_id"))]
    if not df["claim_amount"].notna().any():
        warnings.append("源表没有赔款/赔付率数据，报告中赔付率相关列留空。")
    if not df["yoy_pct"].notna().any():
        warnings.append("源表没有同比数据，报告中同比与增速相关列留空。")
    if any(d["missing"] for d in diag_all):
        warnings.append("规则中有未匹配上的列：%s" %
                        "、".join(sorted({m for d in diag_all for m in d["missing"]})))

    if schema.get("kind") == "c1_long":
        return _as_c1(df, raw, path, rmonth, info, warnings, markers)
    return _as_long(df, path, rmonth, info, warnings)


def _ensure_all_rows(std: pd.DataFrame) -> pd.DataFrame:
    """每个 (粒度, 地市, 类别) 补一行 ALL 合计，保证份额与排名有分母。"""
    keys = ["data_grain", "region", "category"]
    has = std[std["company_code"] == ALL_COMPANY].groupby(keys, dropna=False).size()
    detail = std[std["company_code"] != ALL_COMPANY]
    if detail.empty:
        return std
    # 源表可能根本没有赔款列（如 C3 只报保费）；全空时不要算出 0% 赔付率误导人
    has_claim = bool(detail["claim_amount"].notna().any())
    agg = {"company_name": "first", "premium_cumulative": "sum",
           "premium_current": "sum"}
    if has_claim:
        agg["claim_amount"] = "sum"
    g = detail.groupby(keys, dropna=False).agg(agg).reset_index()
    add = []
    for _, r in g.iterrows():
        k = tuple(r[c] for c in keys)
        if k in has.index:
            continue
        prem = r["premium_cumulative"]
        claim = r["claim_amount"] if has_claim else None
        add.append({
            "report_month": std["report_month"].iloc[0] if len(std) else "",
            "data_grain": r["data_grain"], "region_code": None, "region": r["region"],
            "company_code": ALL_COMPANY, "company_name": "合计（自动汇总）",
            "category": r["category"],
            "premium_cumulative": prem, "premium_current": r["premium_current"],
            "yoy_pct": None, "claim_amount": claim,
            "loss_ratio_pct": (round(claim / prem * 100, 2)
                               if (has_claim and prem) else None),
        })
    if add:
        std = pd.concat([std, pd.DataFrame(add)[REQUIRED_COLUMNS]], ignore_index=True)
    return std


def _as_long(df: pd.DataFrame, path: str, rmonth: str, info: dict,
             warnings: list) -> tuple[MarketData, None, dict]:
    std = df[REQUIRED_COLUMNS].copy()
    std = _ensure_all_rows(std)
    # 补「全险种」：三大类相加
    if "全险种" not in set(std["category"].dropna().astype(str)):
        parts = std[(std["category"] != "全险种") &
                    (std["company_code"] == ALL_COMPANY)].copy()
        if len(parts):
            has_claim = bool(parts["claim_amount"].notna().any())
            agg = {"premium_cumulative": "sum", "premium_current": "sum"}
            if has_claim:
                agg["claim_amount"] = "sum"
            g = parts.groupby(["data_grain", "region"], dropna=False).agg(agg).reset_index()
            g["report_month"] = rmonth
            g["region_code"] = None
            g["company_code"] = ALL_COMPANY
            g["company_name"] = "合计（自动汇总）"
            g["category"] = "全险种"
            g["yoy_pct"] = None
            if has_claim:
                g["claim_amount"] = g["claim_amount"]
                g["loss_ratio_pct"] = (g["claim_amount"] /
                                       g["premium_cumulative"] * 100).round(2)
            else:
                g["claim_amount"] = None
                g["loss_ratio_pct"] = None
            std = pd.concat([std, g[REQUIRED_COLUMNS]], ignore_index=True)
    std = std.reset_index(drop=True)
    md = MarketData(df=std, report_month=rmonth, source_path=path,
                    sheet_name="、".join(info["sheets"][:6]),
                    mode="schema_long", warnings=warnings)
    info["standard_rows"] = int(len(std))
    return md, None, info


def _as_c1(df: pd.DataFrame, raw: pd.DataFrame, path: str, rmonth: str,
           info: dict, warnings: list, markers: list) -> tuple[MarketData, C1Data, dict]:
    det = pd.DataFrame(index=df.index)
    det["report_month"] = rmonth
    det["data_grain"] = df["data_grain"]
    det["region"] = df["region"]
    det["company_code"] = df["company_code"]
    det["company_name"] = df["company_name"]
    det["record_type"] = raw["record_type"].map(
        lambda v: "" if v is None else str(v).strip()) if "record_type" in raw else ""
    pname = raw["product_name"].map(lambda v: "" if v is None else str(v).strip()) \
        if "product_name" in raw else pd.Series([""] * len(df))
    det["product_name"] = pname
    pcat = raw["product_category"].map(lambda v: "" if v is None else str(v).strip()) \
        if "product_category" in raw else None
    if pcat is None:
        def guess(n):
            s = str(n)
            if "非农" in s or "非车" in s:
                return "非农非车"
            if "农" in s:
                return "农险"
            if "车" in s and "非车" not in s:
                return "车险"
            return "非农非车"
        pcat = pname.map(guess)
    det["product_category"] = pcat
    det["product_parent"] = raw["product_parent"].map(
        lambda v: "" if v is None else str(v).strip()) if "product_parent" in raw else None
    lvl = pd.to_numeric(raw["product_level"], errors="coerce") \
        if "product_level" in raw else pd.Series([None] * len(df))
    det["product_level"] = lvl.fillna(pname.map(lambda n: 1 if any(
        m in str(n) for m in markers) else 2))
    for f in ("premium_current", "premium_cumulative", "yoy_pct",
              "market_share_pct", "claim_amount", "loss_ratio_pct"):
        det[f] = df[f]
    det = det[DETAIL_COLS].reset_index(drop=True)

    # 若源表没有 level=1 父级行，按 (粒度, 地区, 主体, 大类) 汇总生成，保证 8 分表可出
    if not (det["product_level"] == 1).any():
        sub = det[det["product_level"] != 1]
        g = sub.groupby(["data_grain", "region", "company_code", "company_name",
                         "product_category"], dropna=False).agg({
            "premium_cumulative": "sum", "premium_current": "sum",
            "claim_amount": "sum"}).reset_index()
        labels = {"车险": "车险合计", "农险": "农险合计",
                  "非农非车": "非农非车险合计", "非农非车险": "非农非车险合计"}
        g["product_name"] = g["product_category"].map(lambda c: labels.get(str(c), str(c) + "合计"))
        g["product_level"] = 1
        g["product_parent"] = None
        g["record_type"] = g["company_code"].map(
            lambda c: "合计" if str(c) == ALL_COMPANY else "明细")
        g["report_month"] = rmonth
        for f in ("yoy_pct", "market_share_pct", "loss_ratio_pct"):
            g[f] = None
        det = pd.concat([det, g[DETAIL_COLS]], ignore_index=True)
        warnings.append("源表无父级(大类合计)行，已按子险种自动汇总生成，供 8 分表使用。")
    std = _to_standard(det, rmonth)
    if std.empty:
        raise ValueError("按规则生成的大类标准层为空：请检查 category_map / product_name 是否含大类关键词。")
    c1 = C1Data(detail=det, standard=std, source_kind="c1_long",
                sheets=info["sheets"], report_month=rmonth,
                warnings=warnings, source_path=path)
    info["detail_rows"] = int(len(det))
    info["standard_rows"] = int(len(std))
    return c1.market_data(), c1, info
