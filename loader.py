# -*- coding: utf-8 -*-
"""车险 IAHB_01 Excel 解析器：把原始单元格解析为规整的「长表」数据层。

v3.0「月度版（含周）」：
  - 依据 sheet 结构自动识别周版 / 月版，分别套用对应列位映射
  - 月版去掉周维度（periods = [月, 年]）
  - 自动发现同目录下的配套文件：平台运行情况 / 燃油家用车 / 分车型
  - 以 zz全省 / zz合计 行作为行业总量（分母），明细公司行不参与总量求和
"""
from __future__ import annotations

import glob
import os

import pandas as pd

import config as C


def _num(v):
    try:
        if v is None or (isinstance(v, float) and v != v):
            return None
        return float(v)
    except (TypeError, ValueError):
        return None


def _s(v):
    return "" if v is None or (isinstance(v, float) and v != v) else str(v).strip()


def _is_total(name: str) -> bool:
    return any(m in name for m in C.TOTAL_MARKERS)


def _base_row(city, comp, version):
    return {"city": city, "company": comp, "short": C.COMPANY_SHORT.get(comp, comp),
            "is_total": _is_total(comp), "is_prov": city == "zz全省", "version": version}


def _find_sibling(directory: str, *keywords: str, ext: str = ".xlsx") -> str | None:
    """在同目录（含子目录）按关键词找配套文件。"""
    if not directory or not os.path.isdir(directory):
        return None
    for k in keywords:
        hits = sorted(glob.glob(os.path.join(directory, "**", "*" + k + "*" + ext), recursive=True))
        hits = [h for h in hits if not os.path.basename(h).startswith("~$")]
        if hits:
            return hits[0]
    return None


def _load_fuelcar(path: str, version: str) -> pd.DataFrame:
    """燃油家用车：周版为内嵌 sheet，月版为独立文件。统一为长表。"""
    rows = []

    def add(city, comp, period, vals):
        r = _base_row(city, comp, version)
        r.update(period=period, **vals)
        rows.append(r)

    if version == "weekly":
        d = pd.read_excel(path, sheet_name="新增-家用燃油车", header=None)
        for i in range(6, len(d)):
            city, comp = _s(d.iat[i, 0]), _s(d.iat[i, 1])
            if not city or not comp:
                continue
            for p in C.PERIODS_W:
                cols = C.RY[p]
                v = [_num(d.iat[i, x]) for x in cols]
                add(city, comp, p, {
                    "all_prem": v[0], "all_prem_yoy": v[1], "fuel_prem": v[2],
                    "fuel_prem_yoy": v[3], "fuel_ratio": v[4],
                    "fuel_jx": v[5], "fuel_sy": v[7],
                })
    else:
        if not path or not os.path.exists(path):
            return pd.DataFrame(rows)
        for sheet, period in [("当月", "月"), ("累计", "年")]:
            try:
                d = pd.read_excel(path, sheet_name=sheet, header=None)
            except Exception:
                continue
            for i in range(2, len(d)):
                comp = _s(d.iat[i, 1])
                if not comp:
                    continue
                add("zz全省", comp, period, {
                    "all_pol": _num(d.iat[i, 2]), "all_pol_last": _num(d.iat[i, 3]),
                    "fuel_pol": _num(d.iat[i, 4]), "fuel_pol_last": _num(d.iat[i, 5]),
                    "pol_yoy": _num(d.iat[i, 6]), "pol_share": _num(d.iat[i, 7]),
                    "pol_ratio": _num(d.iat[i, 8]),
                    "all_prem": _num(d.iat[i, 9]), "all_prem_last": _num(d.iat[i, 10]),
                    "fuel_prem": _num(d.iat[i, 11]), "fuel_prem_last": _num(d.iat[i, 12]),
                    "prem_yoy": _num(d.iat[i, 13]), "prem_share": _num(d.iat[i, 14]),
                    "fuel_ratio": _num(d.iat[i, 15]),
                })
    return pd.DataFrame(rows)


def _load_platform(path: str) -> dict:
    """平台运行情况：渠道结构 + 公司地市交强险/商业险过程指标。"""
    out = {"channel": pd.DataFrame(), "process": pd.DataFrame(), "city_process": pd.DataFrame()}
    if not path or not os.path.exists(path):
        return out
    try:
        xl = pd.ExcelFile(path)
    except Exception:
        return out

    if "公司渠道" in xl.sheet_names:
        d = pd.read_excel(path, sheet_name="公司渠道", header=None)
        groups = [(4, "传统直销"), (8, "新渠道直销"), (12, "电话网络直销"),
                  (16, "专业代理"), (20, "兼业代理"), (24, "保险经纪"), (28, "其他")]
        rows = []
        seen = set()
        for i in range(4, len(d)):
            comp = _s(d.iat[i, 1])
            if not comp:
                continue
            if comp in seen:
                break  # 该表按「全省 45 家 → 各地市 45 家」分段堆叠，只取第一段（全省口径）
            seen.add(comp)
            rec = {"公司": comp, "简称": C.COMPANY_SHORT.get(comp, comp),
                   "件数": _num(d.iat[i, 2]), "保费": _num(d.iat[i, 3])}
            total = rec["保费"] or 0
            for c, name in groups:
                rec[name] = _num(d.iat[i, c + 1]) if c + 1 < d.shape[1] else None
            for c, name in groups:
                v = rec.get(name)
                rec[name + "占比%"] = (v / total * 100 if v is not None and total else None)
            rows.append(rec)
        out["channel"] = pd.DataFrame(rows)

    proc_rows = []
    for sheet, kind in [("公司地市--商业险", "商业险"), ("公司地市--交强险", "交强险")]:
        if sheet not in xl.sheet_names:
            continue
        d = pd.read_excel(path, sheet_name=sheet, header=None)
        seen = set()
        for i in range(4, len(d)):
            short = _s(d.iat[i, 1])
            if not short:
                continue
            if short in seen:
                break  # 同样按「全省 → 分地市」分段，只取全省第一段
            seen.add(short)
            proc_rows.append({
                "险种": kind, "公司": short,
                "询价年": _num(d.iat[i, 2]), "询价月": _num(d.iat[i, 3]),
                "确认年": _num(d.iat[i, 4]), "确认月": _num(d.iat[i, 5]),
                "确认比%": (_num(d.iat[i, 6]) * 100 if _num(d.iat[i, 6]) is not None else None),
                "签单件数": _num(d.iat[i, 7]), "续保件数": _num(d.iat[i, 8]),
                "续保率%": (_num(d.iat[i, 10]) * 100 if _num(d.iat[i, 10]) is not None else None),
            })
    out["process"] = pd.DataFrame(proc_rows)
    out["city_process"] = out["process"]
    return out


def _load_cartype(folder_or_file: str) -> pd.DataFrame:
    """分车型：全量/新车 × 投保/起保 的分公司汇总明细。"""
    if not folder_or_file:
        return pd.DataFrame()
    files = []
    if os.path.isdir(folder_or_file):
        for name in ["全量_投保.xlsx", "全量_起保.xlsx", "新车_投保.xlsx", "新车_起保.xlsx"]:
            files.extend(glob.glob(os.path.join(folder_or_file, "**", name), recursive=True)[:1])
    elif os.path.isfile(folder_or_file):
        files = [folder_or_file]
    rows = []
    for f in files:
        base = os.path.basename(f)
        kou = "投保" if "投保" in base else "起保"
        cat = "新车" if "新车" in base else "全量"
        try:
            xl = pd.ExcelFile(f)
            # 优先精确匹配「全量(分公司)」「新车(分公司)」这类全省汇总表；
            # 新车文件里还有「分地市新车(分公司)」明细表（列位不同：c1=地市名），
            # 不能被 "(分公司)" 模糊匹配到，否则公司/保费全读偏。
            sheet = next((s for s in xl.sheet_names if _s(s) == f"{cat}(分公司)"), None)
            if sheet is None:
                sheet = next((s for s in xl.sheet_names
                              if "(分公司)" in s and "分地市" not in s), None)
            if sheet is None:
                sheet = next((s for s in xl.sheet_names if "(分公司)" in s), xl.sheet_names[-1])
            d = pd.read_excel(f, sheet_name=sheet, header=None)
            xl.close()
        except Exception:
            continue
        for i in range(2, len(d)):
            code = _s(d.iat[i, 1])
            if not code:
                continue
            rows.append({"口径": kou, "类别": cat, "险种": _s(d.iat[i, 0]),
                         "代码": code, "公司": C.CODE_MAP.get(code, code),
                         "使用性质": _s(d.iat[i, 2]), "车辆种类": _s(d.iat[i, 3]),
                         "保单数": _num(d.iat[i, 4]), "保单数同期": _num(d.iat[i, 5]),
                         "保费": _num(d.iat[i, 6]), "保费同期": _num(d.iat[i, 7])})
    return pd.DataFrame(rows)


def _load_one(path: str, extra_dir: str | None = None, companions: bool = True) -> dict:
    """单个主表解析（不叠加最新周）。companions=False 时跳过配套文件加载。"""
    xl = pd.ExcelFile(path)
    version = C.detect_version(xl)
    maps = C.maps_for(version)
    QD, BK, QB = maps["qd"], maps["bk"], maps["qb"]
    periods, cur = maps["periods"], maps["cur"]

    needed = ["签单口径", "起保口径", "4月新增-车险业务分板块统计", "说明", "统计区间"]
    if version == "weekly":
        needed.append("新增-家用燃油车")
    missing = [s for s in needed if s not in xl.sheet_names]
    if missing:
        raise ValueError(f"缺少必要工作表：{missing}；实际：{xl.sheet_names}")

    raw = {s: pd.read_excel(path, sheet_name=s, header=None) for s in needed}
    out = {"source": path, "sheets": raw, "version": version,
           "periods": periods, "cur": cur,
           "period_desc": C.PERIOD_DESC_W if version == "weekly" else C.PERIOD_DESC_M}

    out["interval"] = {_s(raw["统计区间"].iloc[i, 0]): _s(raw["统计区间"].iloc[i, 1])
                       for i in range(len(raw["统计区间"])) if _s(raw["统计区间"].iloc[i, 0])}
    out["notes"] = [_s(v) for v in raw["说明"].iloc[:, 0].tolist() if _s(v)]

    # ---- 签单口径 ----
    qd = raw["签单口径"]
    qd_rows = []
    for i in range(6, len(qd)):
        city, comp = _s(qd.iat[i, 0]), _s(qd.iat[i, 1])
        if not city or not comp:
            continue
        r = _base_row(city, comp, version)
        for p in periods:
            c = QD["overall"][p]
            r[f"prem_{p}"] = _num(qd.iat[i, c[0]])
            r[f"last_{p}"] = _num(qd.iat[i, c[1]]) if c[1] is not None else None
            r[f"yoy_{p}"] = _num(qd.iat[i, c[2]])
            r[f"share_{p}"] = _num(qd.iat[i, c[3]])
        for p in periods:
            if p not in QD["house"]:
                continue
            for eng, cols in QD["house"][p].items():
                r[f"house_{eng}_{p}"] = _num(qd.iat[i, cols[0]])
                r[f"jx_{eng}_{p}"] = _num(qd.iat[i, cols[1]])
                r[f"jxratio_{eng}_{p}"] = _num(qd.iat[i, cols[2]])
                r[f"sy_{eng}_{p}"] = _num(qd.iat[i, cols[3]])
                r[f"syratio_{eng}_{p}"] = _num(qd.iat[i, cols[4]])
        for p in periods:
            if p not in QD["price"]:
                continue
            pc = QD["price"][p]
            r[f"bprem_{p}"] = _num(qd.iat[i, pc["prem"][0]])
            r[f"byoy_{p}"] = _num(qd.iat[i, pc["prem"][2]])
            for eng in ["全车型", "非新能源", "新能源"]:
                for sub, col in zip(C.PRICE_SUB, pc[eng]):
                    r[f"price_{eng}_{sub}_{p}"] = _num(qd.iat[i, col])
            r[f"discount_{p}"] = _num(qd.iat[i, pc["折扣率"]])
            r[f"fee_{p}"] = _num(qd.iat[i, pc["手续费率"]])
        qd_rows.append(r)
    out["qd"] = pd.DataFrame(qd_rows)

    # ---- 起保口径 ----
    qb = raw["起保口径"]
    qb_rows = []
    for i in range(5, len(qb)):
        city, comp = _s(qb.iat[i, 0]), _s(qb.iat[i, 1])
        if not city or not comp:
            continue
        r = _base_row(city, comp, version)
        for p in periods:
            r[f"qb_{p}"], r[f"qb_yoy_{p}"], r[f"qb_share_{p}"] = [_num(qb.iat[i, x]) for x in QB[p]]
        qb_rows.append(r)
    out["qb"] = pd.DataFrame(qb_rows)

    # ---- 分板块 ----
    bk = raw["4月新增-车险业务分板块统计"]
    bk_rows = []
    for i in range(5, len(bk)):
        city, comp = _s(bk.iat[i, 0]), _s(bk.iat[i, 1])
        if not city or not comp:
            continue
        r = _base_row(city, comp, version)
        for p in periods:
            for eng in ["非新能源", "新能源"]:
                for seg in C.SEGMENTS:
                    c0, c1, c2 = BK[p][eng][seg]
                    r[f"bk_{eng}_{seg}_{p}"] = _num(bk.iat[i, c0])
                    r[f"bk_{eng}_{seg}_last_{p}"] = _num(bk.iat[i, c1])
                    r[f"bk_{eng}_{seg}_yoy_{p}"] = _num(bk.iat[i, c2])
                r[f"bk_{eng}_sum_{p}"] = sum((_num(bk.iat[i, BK[p][eng][s][0]]) or 0) for s in C.SEGMENTS)
                r[f"bk_{eng}_last_sum_{p}"] = sum((_num(bk.iat[i, BK[p][eng][s][1]]) or 0) for s in C.SEGMENTS)
        bk_rows.append(r)
    out["bk"] = pd.DataFrame(bk_rows)

    # ---- 燃油家用车（周版内嵌 / 月版独立）----
    directory = extra_dir or os.path.dirname(os.path.abspath(path))
    fuel_path = path if version == "weekly" else _find_sibling(directory, "燃油家用车")
    out["ry"] = _load_fuelcar(fuel_path, version)
    out["plat_path"], out["fuel_path"] = None, ("" if version == "weekly" else (fuel_path or ""))
    out["platform"] = {"channel": pd.DataFrame(), "process": pd.DataFrame(),
                       "city_process": pd.DataFrame()}
    out["cartype"] = pd.DataFrame()
    if not companions:
        return out

    # ---- 月版新增：平台运行 / 分车型（自动发现同目录配套文件）----
    plat_path = _find_sibling(directory, "平台运行情况")
    out["platform"] = _load_platform(plat_path)
    cartype_dir = directory
    folder_guess = _find_sibling(directory, "分车型", ext=".rar")
    direct = _find_sibling(directory, "全量_投保")
    if direct:
        cartype_dir = os.path.dirname(direct)
    elif folder_guess:
        # rar 同级目录下递归找解压后的 全量_投保.xlsx
        base = os.path.dirname(folder_guess)
        hits = glob.glob(os.path.join(base, "**", "全量_投保.xlsx"), recursive=True)
        hits = [h for h in hits if not os.path.basename(h).startswith("~$")]
        cartype_dir = os.path.dirname(hits[0]) if hits else folder_guess
    out["cartype"] = _load_cartype(cartype_dir)
    out["plat_path"] = plat_path
    out["fuel_path"] = "" if version == "weekly" else (fuel_path or "")
    return out


def _find_week_file(directory: str, exclude: str) -> str | None:
    """在目录（含子目录）里找「周版承保情况统计」主表，用于叠加最新周分析。

    判定：工作表同时含「签单口径」「起保口径」「新增-家用燃油车」（周版主表特征），
    不依赖文件名。平台运行 / 燃油家用车 / 分车型配套文件均无这些 sheet，不会误判。
    排除主表自身与 ~$ 临时文件。找不到返回 None（不报错、纯月报照常出）。
    """
    if not directory or not os.path.isdir(directory):
        return None
    hits = sorted(glob.glob(os.path.join(directory, "**", "*.xls*"), recursive=True))
    need = {"签单口径", "起保口径", "新增-家用燃油车"}
    for h in hits:
        b = os.path.basename(h)
        if b.startswith("~$") or os.path.abspath(h) == os.path.abspath(exclude):
            continue
        try:
            xl = pd.ExcelFile(h)
            names = set(xl.sheet_names)
            xl.close()
            if need <= names:
                return h
        except Exception:
            continue
    return None


def load(path: str, extra_dir: str | None = None, week_path: str | None = None,
         auto_week: bool = True) -> dict:
    """读取主表（月/周自动识别），并可选叠加一份「最新周」周版统计表。

    v3.1：月版主表 + 最新周表 → 报告在月度分析之外增加「最新周 × 上月月报」
    跨期趋势对比。周表通过 week_path 显式传入，或在 extra_dir / 主表同目录
    自动发现；仅当主表为 monthly 且找到周版主表时才叠加，其余情况零影响。
    """
    out = _load_one(path, extra_dir=extra_dir)
    out["week"] = None
    out["week_path"] = None
    if out["version"] != "monthly":
        return out
    cand = week_path
    if not cand and auto_week:
        cand = _find_week_file(extra_dir or os.path.dirname(os.path.abspath(path)), path)
    if cand and os.path.abspath(cand) != os.path.abspath(path) and os.path.exists(cand):
        try:
            w = _load_one(cand, companions=False)
            if w["version"] == "weekly":
                out["week"] = w
                out["week_path"] = cand
        except Exception:
            pass
    return out
