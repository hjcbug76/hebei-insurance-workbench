# -*- coding: utf-8 -*-
"""Excel 报告生成（零数据库依赖）。

把 sheets.compute_sheets() 产出的 N 张分表写成一份带样式的多 Sheet Excel 报告。
保留 build_report(md, out_path, ...) 旧签名，scripts/run_report.py 可继续直接使用。
"""
from __future__ import annotations

import os
from datetime import datetime

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import config
from .loader import MarketData
from .sheets import compute_sheets

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
ME_FILL = PatternFill("solid", fgColor="FFF2CC")
NOTE_FILL = PatternFill("solid", fgColor="F2F0EA")
HEADER_FONT = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name="微软雅黑", size=10)
BOLD_FONT = Font(name="微软雅黑", size=10, bold=True)
TITLE_FONT = Font(name="微软雅黑", size=15, bold=True, color="1F3864")
SUB_FONT = Font(name="微软雅黑", size=10, color="5A5750")
THIN = Side(style="thin", color="DAD6CC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _clean(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    if isinstance(v, np.bool_):
        return bool(v)
    if isinstance(v, (datetime, pd.Timestamp)):
        return str(v)
    return v


def _fmt_for(col: str) -> str | None:
    c = str(col)
    if any(k in c for k in ("排名", "主体数", "行数", "数量", "数")) and "%" not in c:
        return "0"
    if "pp" in c:
        return "+0.00;-0.00"
    if "%" in c:
        return "0.00"
    if any(k in c for k in ("保费", "赔款", "金额", "收入")):
        return "#,##0.00"
    return None


def _width(col: str, series: pd.Series) -> int:
    def visual_len(s):
        return sum(2 if ord(ch) > 127 else 1 for ch in str(s))
    base = visual_len(col)
    try:
        sample = series.dropna().astype(str).head(60)
        body = max((visual_len(x) for x in sample), default=0)
    except Exception:                                    # noqa: BLE001
        body = 0
    return max(10, min(46, int(max(base, min(body, 40)) * 1.15) + 3))


def _write_table(ws, df: pd.DataFrame, start_row: int = 1,
                 me_mark_col: str | None = None,
                 me_mark_value: str = "★") -> int:
    cols = list(df.columns)
    formats = {c: _fmt_for(c) for c in cols}

    for j, c in enumerate(cols, 1):
        cell = ws.cell(row=start_row, column=j, value=str(c))
        cell.fill, cell.font, cell.border = HEADER_FILL, HEADER_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[start_row].height = 30

    for i, (_, row) in enumerate(df.iterrows(), start=start_row + 1):
        is_me = bool(me_mark_col and me_mark_col in cols
                     and str(row[me_mark_col]) == me_mark_value)
        for j, c in enumerate(cols, 1):
            v = _clean(row[c])
            cell = ws.cell(row=i, column=j, value=v)
            cell.font = BOLD_FONT if is_me else BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if is_me:
                cell.fill = ME_FILL
            if formats[c] and isinstance(v, (int, float)) and not isinstance(v, bool):
                cell.number_format = formats[c]
    for j, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(j)].width = _width(c, df[c])
    return start_row + len(df) + 2


def _write_cover(ws, df: pd.DataFrame):
    ws["A1"] = str(df.iloc[0]["内容"]) if len(df) else "分析报告"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:B1")
    ws.row_dimensions[1].height = 32
    r = 3
    for _, row in df.iloc[1:].iterrows():
        k, v = _clean(row["项目"]), _clean(row["内容"])
        if k is None and v is None:
            r += 1
            continue
        a = ws.cell(row=r, column=1, value=k)
        b = ws.cell(row=r, column=2, value=v)
        a.font = BOLD_FONT if k else SUB_FONT
        b.font = SUB_FONT
        a.fill = NOTE_FILL
        a.alignment = Alignment(vertical="center")
        b.alignment = Alignment(vertical="center", wrap_text=True)
        r += 1
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 108
    ws.freeze_panes = "A3"


def build_report(md: MarketData, out_path: str,
                 me_code: str | None = None,
                 peers: list | None = None,
                 top_n: int | None = None,
                 me_name: str | None = None,
                 detail_categories: list | None = None,
                 include_raw: bool = False,
                 sheets=None) -> str:
    """生成完整报告，返回输出文件路径。sheets 可由 pipeline 传入以复用计算结果。"""
    me_code = me_code or config.ME_CODE
    me_name = me_name or config.ME_NAME
    peers = list(peers) if peers is not None else list(config.PEER_CODES)
    top_n = int(top_n) if top_n is not None else config.TOP_N

    if sheets is None:
        sheets = compute_sheets(md, me_code, me_name, peers, top_n,
                                detail_categories=detail_categories,
                                include_raw=include_raw)

    wb = Workbook()
    wb.remove(wb.active)
    for name, df in sheets.items():
        ws = wb.create_sheet(name[:31])          # Excel sheet 名上限 31 字符
        if name.endswith("说明") or name.startswith("0_"):
            _write_cover(ws, df)
        else:
            title = f"{name}　|　报告期 {md.report_month}　|　{me_name}（{me_code}）"
            ws["A1"] = title
            ws["A1"].font = TITLE_FONT
            try:
                ws.merge_cells(start_row=1, start_column=1,
                               end_row=1, end_column=max(2, min(len(df.columns), 12)))
            except Exception:                            # noqa: BLE001
                pass
            ws.row_dimensions[1].height = 28
            mark = "是否我司" if "是否我司" in df.columns else None
            _write_table(ws, df, start_row=3, me_mark_col=mark, me_mark_value="★")
            ws.freeze_panes = "B4"
            if len(df.columns) > 1:
                ws.auto_filter.ref = (f"A3:{get_column_letter(len(df.columns))}"
                                      f"{3 + len(df)}")

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return out_path


def write_workbook(sheets, out_path: str, title: str = "") -> str:
    """把任意 {表名: DataFrame} 写成带样式的多 Sheet Excel（专题报告用）。

    与 build_report 的区别：不依赖 MarketData，也不需要报告期；
    名称含「说明 / 封面」的表按两列说明页排版，其余按数据表排版。
    """
    wb = Workbook()
    wb.remove(wb.active)
    for name, df in sheets.items():
        ws = wb.create_sheet(str(name)[:31])
        if "说明" in str(name) or "封面" in str(name):
            if "项目" in df.columns and "内容" in df.columns:
                _write_cover(ws, df)
            else:
                _write_table(ws, df, 1)
            continue
        if title:
            ws["A1"] = f"{name}　|　{title}"
            ws["A1"].font = TITLE_FONT
            try:
                ws.merge_cells(start_row=1, start_column=1, end_row=1,
                               end_column=max(2, min(len(df.columns), 12)))
            except Exception:                            # noqa: BLE001
                pass
            ws.row_dimensions[1].height = 28
        start = 3 if title else 1
        mark = "是否我司" if "是否我司" in df.columns else None
        _write_table(ws, df, start_row=start, me_mark_col=mark, me_mark_value="★")
        ws.freeze_panes = f"B{start + 1}"
        if len(df.columns) > 1 and len(df):
            ws.auto_filter.ref = (f"A{start}:{get_column_letter(len(df.columns))}"
                                  f"{start + len(df)}")
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return out_path
