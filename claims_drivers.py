# -*- coding: utf-8 -*-
"""理赔高企的成因层数据：承保结构 × 理赔过程 × 同业对标 × 结构分解。

对标主体：国寿财险（我司）、人保、太保、平安、阳光、中华联合。
数据交叉：月度承保主表 / 分板块 / 分车型 / 燃油家用车 / 最新周表 / 平台理赔。
"""
from __future__ import annotations

import os

import pandas as pd

import claims_data as K
import config as C

BASE = K.DEFAULT_BASE
MAIN = K._find(BASE, "*车险承保情况统计*.xlsx", "IAHB_01-2026年10月车险承保情况统计*.xlsx")
PLATFORM = K._find(BASE, "*平台运行情况*.xlsx")
WEEK = K._find(BASE, "*最新周*.xlsx")

CARTYPE_FOLDER = os.path.join(BASE, "分车型", "解包")
TARGETS = ["国寿财险", "人保财险", "太保财险", "平安产险", "阳光产险", "中华财险"]
DISPLAY = {"国寿财险": "国寿财险(我司)", "人保财险": "人保财险", "太保财险": "太保财险",
           "平安产险": "平安产险", "阳光产险": "阳光产险", "中华财险": "中华联合"}
ALIAS = {"平安财险": "平安产险", "阳光财险": "阳光产险", "中华联合": "中华财险",
         "安华农业": "安华农险", "华安财险": "华安保险", "英大泰和": "英大财险",
         "永安财险": "永安保险", "建信": "建信财险"}
KIND_CODE = {"商业险": "iaca", "交强险": "iaci"}  # 已核实：iaca 件均约1668元=商业，iaci 约848元=交强


def _s(v):
    return K._s(v)


def _n(v):
    return K._n(v)


def _norm(name: str) -> str:
    name = _s(name)
    return ALIAS.get(name, name)


def _coarse_vehicle(v: str) -> str:
    v = _s(v)
    if "六座以下客车" in v:
        return "六座以下客车"
    if "客车" in v or "拖拉" in v and "客运" in v:
        return "六座以上客车"
    if "挂车" in v:
        return "挂车"
    if "摩托" in v or "拖拉" in v or "三轮" in v or "低速载货" in v:
        return "摩托车拖拉机"
    if "特种" in v or "罐车" in v:
        return "特种车"
    if "十吨以上货车" in v:
        return "十吨以上货车"
    if "货车" in v or "货运" in v:
        if "二吨以下" in v:
            return "二吨以下货车"
        return "二吨至十吨货车"
    return "其他"


def _coarse_use(v: str) -> str:
    v = _s(v)
    if v.startswith("营业"):
        return "营业"
    if v.startswith("非营业"):
        return "非营业"
    return "不区分"


def _fmt(v, d=2, pct=False):
    if v is None or v != v:
        return "—"
    return f"{v * 100:.{d}f}%" if pct else f"{v:,.{d}f}"


# ---------------- 承保结构 ----------------

def main_structure(path=None):
    """主表省级行：年签单、家用车/新能源、分板块、定价系数。"""
    path = path or MAIN
    out = {}
    xl = pd.ExcelFile(path)
    qd = pd.read_excel(path, sheet_name="签单口径", header=None)
    bk = pd.read_excel(path, sheet_name="4月新增-车险业务分板块统计", header=None)
    for i in range(6, len(qd)):
        if _s(qd.iat[i, 0]) != "zz全省":
            continue
        short = C.COMPANY_SHORT.get(_s(qd.iat[i, 1]), _s(qd.iat[i, 1]))
        tot = _n(qd.iat[i, 8]) or 0
        house = _n(qd.iat[i, 41]) or 0
        nev_house = _n(qd.iat[i, 46]) or 0
        rec = {"签单年保费": tot, "家用车保费": house, "新能源家用车保费": nev_house,
               "家用车占比": house / tot if tot else None,
               "新能源渗透(家用)": nev_house / house if house else None,
               "自主定价系数": _n(qd.iat[i, 77]), "折扣率均值": _n(qd.iat[i, 92]),
               "手续费率最高": _n(qd.iat[i, 93])}
        out[short] = rec
    for i in range(6, len(bk)):
        if _s(bk.iat[i, 0]) != "zz全省":
            continue
        short = C.COMPANY_SHORT.get(_s(bk.iat[i, 1]), _s(bk.iat[i, 1]))
        if short not in out:
            continue
        nonnev = sum(_n(bk.iat[i, c]) or 0 for c in (32, 35, 38, 41, 44))
        nev = sum(_n(bk.iat[i, c]) or 0 for c in (47, 50, 53, 56, 59))
        out[short].update({"分板块年保费": nonnev + nev, "新能源保费": nev,
                           "新能源占比": nev / (nonnev + nev) if nonnev + nev else None,
                           "营业货车占比": ((_n(bk.iat[i, 38]) or 0) + (_n(bk.iat[i, 41]) or 0)
                                     + (_n(bk.iat[i, 44]) or 0) + (_n(bk.iat[i, 53]) or 0)
                                     + (_n(bk.iat[i, 56]) or 0) + (_n(bk.iat[i, 59]) or 0)) / (nonnev + nev)
                           if nonnev + nev else None})
    xl.close()
    return out


def cartype_structure(folder=None):
    """分车型全量/新车：车型权重、新车占比、件均保费。"""
    folder = folder or CARTYPE_FOLDER
    def load(fname, sheet):
        path = os.path.join(folder, fname)
        d = pd.read_excel(path, sheet_name=sheet, header=None)
        rows = []
        for i in range(2, len(d)):
            code = _s(d.iat[i, 1])
            if not code:
                continue
            rows.append({"公司": C.CODE_MAP.get(code, code), "代码": code,
                         "险种": "商业险" if _s(d.iat[i, 0]) == "iaca" else "交强险",
                         "使用性质": _coarse_use(d.iat[i, 2]),
                         "车型组": _coarse_vehicle(d.iat[i, 3]),
                         "保单数": _n(d.iat[i, 4]) or 0, "保费": _n(d.iat[i, 6]) or 0})
        return rows

    full = load("全量_投保.xlsx", "全量(分公司)") + load("全量_起保.xlsx", "全量(分公司)")
    new = load("新车_投保.xlsx", "新车(分公司)") + load("新车_起保.xlsx", "新车(分公司)")
    out = {}
    for comp in set(r["公司"] for r in full):
        f = [r for r in full if r["公司"] == comp]
        n = [r for r in new if r["公司"] == comp]
        fp, np_ = sum(r["保费"] for r in f), sum(r["保费"] for r in n)
        fn, nn = sum(r["保单数"] for r in f), sum(r["保单数"] for r in n)
        out[comp] = {"全量保费": fp, "新车保费": np_, "新车占比": np_ / fp if fp else None,
                     "全量件数": fn, "新车件数": nn,
                     "件均保费": fp / fn if fn else None, "新案件均": np_ / nn if nn else None,
                     "车型权重": {}, "险种保费": {}}
        for r in f:
            key = (r["险种"], r["车型组"], r["使用性质"])
            out[comp]["车型权重"][key] = out[comp]["车型权重"].get(key, 0) + r["保费"]
            out[comp]["险种保费"][r["险种"]] = out[comp]["险种保费"].get(r["险种"], 0) + r["保费"]
    return out


def fuel_structure(base=None):
    """燃油家用车独立表：累计口径燃油保费/保单占比。"""
    base = base or BASE
    f = K._find(base, "*燃油家用车*.xlsx")
    if not f:
        return {}
    d = pd.read_excel(f, sheet_name="累计", header=None)
    out = {}
    for i in range(2, len(d)):
        short = C.COMPANY_SHORT.get(_s(d.iat[i, 1]), _s(d.iat[i, 1]))
        prem, fuel = _n(d.iat[i, 9]) or 0, _n(d.iat[i, 11]) or 0
        cnt, fcnt = _n(d.iat[i, 2]) or 0, _n(d.iat[i, 4]) or 0
        if prem or cnt:
            out[short] = {"燃油保费占比": fuel / prem if prem else None,
                          "燃油保单占比": fcnt / cnt if cnt else None}
    return out


def week_structure(path=None):
    """最新周表：年累计截至 11/15 的家用车/新能源结构（与月报 10/31 对照）。"""
    path = path if path is not None else WEEK
    if not path:
        return {}
    xl = pd.ExcelFile(path)
    ver = C.detect_version(xl)
    maps = C.maps_for(ver)
    qd = pd.read_excel(path, sheet_name="签单口径", header=None)
    out = {}
    house = maps["qd"]["house"]["年"]
    overall = maps["qd"]["overall"]["年"]
    for i in range(6, len(qd)):
        if _s(qd.iat[i, 0]) != "zz全省":
            continue
        short = C.COMPANY_SHORT.get(_s(qd.iat[i, 1]), _s(qd.iat[i, 1]))
        tot = _n(qd.iat[i, overall[0]]) or 0
        h_all = _n(qd.iat[i, house["全部"][0]]) or 0
        h_nev = _n(qd.iat[i, house["新能源"][0]]) or 0
        out[short] = {"周表年保费": tot, "周表家用车": h_all, "周表新能源家用": h_nev,
                      "周表家用车占比": h_all / tot if tot else None,
                      "周表新能源渗透": h_nev / h_all if h_all else None}
    xl.close()
    return out


# ---------------- 理赔过程 ----------------

def peer_claims(platform=None, data=None):
    platform = platform or PLATFORM
    data = data if data is not None else K.load(platform)
    out = {}
    for kind, b in data["kinds"].items():
        for r in b["companies"] + [b["market"]]:
            x = K.derived(r)
            comp = "全省" if r is b["market"] else _norm(r["公司"])
            d = out.setdefault(comp, {"公司": comp})
            d[kind] = {
                "出险率": x["freq"], "简单赔付率": x["simple"], "满期赔付率": x["mature"],
                "报案件数": x["report"], "立案件数": x["register"], "结案件数": x["close"],
                "立案率": x["register"] / x["report"] if x["report"] and x["register"] is not None else None,
                "结案率": x["结案率"], "零结占比": x["零结占比"],
                "小额占比": x.get("小额占比"), "小额占比5k": x.get("小额占比5k"),
                "正常结案": (x["close"] - x["zero"]) if x.get("close") is not None and x.get("zero") is not None else None,
                "未决件数": x["pending_cnt"],                 "未决金额": x["pending_amt"],
                "未决率": x["pending_cnt"] / x["report"] if x["report"] and x["pending_cnt"] is not None else None,
                "结案金额": x["paid"],
                "满期保费": x["earned"], "已决赔款满期": x["paid_earned"],
                "未决赔款满期": x["pending_earned"],
                "未决金额占比": x["pending_amt"] / (x["pending_amt"] + x["paid"])
                if x["pending_amt"] is not None and x["paid"] and (x["pending_amt"] + x["paid"]) else None,
                "案均结案": x["case_avg"], "案均未决": x["案均未决"],
                "支付周期": x["days_avg"], "签单件数": x["policies"], "保费": x["premium"],
                "prev": r.get("prev", {}),
            }
    return out, data


def car_rates(data):
    """平台车辆种类表：粗车型 × 使用性质 → 2026 满期赔付率（全省基准）。"""
    rates = {}
    for kind, rows in data["cartype"].items():
        for r in rows:
            key = (kind, _coarse_vehicle(r["车辆种类"]), _coarse_use(r["使用性质"]))
            if r.get("满期赔付率26") is not None:
                rates[key] = r["满期赔付率26"]
    return rates


def decomposition(cartypes, rates):
    """结构预期赔付率 = Σ(我司各车型保费权重 × 全省该车型赔付率)；残差 = 实际 - 预期。"""
    out = {}
    for comp in TARGETS:
        c = cartypes.get(comp)
        if not c:
            continue
        for kind in ("交强险", "商业险"):
            w = {k: v for k, v in c["车型权重"].items() if k[0] == kind}
            total = sum(w.values())
            if not total:
                continue
            exp, miss, detail = 0.0, 0.0, []
            for (kk, veh, use), prem in w.items():
                rate = rates.get((kind, veh, use))
                if rate is None:
                    rate = rates.get((kind, veh, "不区分"))
                if rate is None:
                    # 该车型组整体均值（跨使用性质）
                    vals = [v for (k2, v2, u2), v in rates.items() if k2 == kind and v2 == veh]
                    rate = sum(vals) / len(vals) if vals else None
                share = prem / total
                if rate is None:
                    miss += share
                    continue
                exp += share * rate
                detail.append((veh, use, share, rate))
            out.setdefault(comp, {})[kind] = {"结构预期": exp / (1 - miss) if miss < 1 else exp,
                                              "未覆盖权重": miss,
                                              "明细": sorted(detail, key=lambda x: -x[2])}
    return out


if __name__ == "__main__":
    m, ct, fu, wk = main_structure(), cartype_structure(), fuel_structure(), week_structure()
    claims, pl = peer_claims()
    dec = decomposition(ct, car_rates(pl))
    for name in TARGETS:
        s, c, f, w = m.get(name, {}), ct.get(name, {}), fu.get(name, {}), wk.get(name, {})
        cl = claims.get(name, {})
        print(f"\n=== {DISPLAY[name]}")
        print("  承保:", f"年保费 {_fmt(s.get('签单年保费')/1e8)}亿 新能源占比 {_fmt(s.get('新能源占比'),pct=True)} "
              f"家用车占比 {_fmt(s.get('家用车占比'),pct=True)} 系数 {_fmt(s.get('自主定价系数'),3)} "
              f"折扣 {_fmt(s.get('折扣率均值'),3)}")
        print("  车型:", f"新车占比 {_fmt(c.get('新车占比'),pct=True)} 件均保费 {_fmt(c.get('件均保费'),0)} "
              f"燃油保费占比 {_fmt(f.get('燃油保费占比'),pct=True)}")
        print("  周表:", f"新能源渗透 {_fmt(w.get('周表新能源渗透'),pct=True)}（月 {_fmt(s.get('新能源渗透(家用)'),pct=True)}）")
        for kind in ("交强险", "商业险"):
            q = cl.get(kind, {})
            de = dec.get(name, {}).get(kind, {})
            print(f"  {kind}: 出险 {_fmt(q.get('出险率'),pct=True)} 简单 {_fmt(q.get('简单赔付率'),pct=True)} "
                  f"满期 {_fmt(q.get('满期赔付率'),pct=True)} 立案 {_fmt(q.get('立案率'),pct=True)} "
                  f"未决率 {_fmt(q.get('未决率'),pct=True)} 时效 {_fmt(q.get('支付周期'),1)} "
                  f"| 结构预期 {_fmt(de.get('结构预期'),pct=True)}")


# ---------------- 基于主表分板块的结构分解（覆盖完整，优先采用）----------------

SEG_TO_VEH = {
    0: ("六座以下客车", "非营业"),
    1: ("二吨以下货车", "非营业"),
    2: ("二吨以下货车", "营业"),
    3: ("二吨至十吨货车", "营业"),
    4: ("十吨以上货车", "营业"),
}
SEG_LABEL = ["家用车险", "非营业2吨以下", "营业2吨以下", "2-10吨货车", "10吨以上货车"]


def segment_weights(path=None):
    """主表分板块年签单的 10 类保费与权重（5 类车型 × 新能源/非新能源）。"""
    path = path or MAIN
    d = pd.read_excel(path, sheet_name="4月新增-车险业务分板块统计", header=None)
    out = {}
    for i in range(6, len(d)):
        if _s(d.iat[i, 0]) != "zz全省":
            continue
        comp = C.COMPANY_SHORT.get(_s(d.iat[i, 1]), _s(d.iat[i, 1]))
        vals = {}
        for ei, energy in enumerate(["非新能源", "新能源"]):
            for si in range(5):
                vals[(energy, si)] = _n(d.iat[i, 32 + ei * 15 + si * 3]) or 0
        total = sum(vals.values())
        out[comp] = {"保费": vals, "权重": {k: v / total for k, v in vals.items()} if total else {}}
    return out


def baseline_rates(pl_data):
    """平台车辆种类表：按签单保费加权的综合（交强+商业）满期赔付率。"""
    buckets = {}
    for kind, rows in pl_data["cartype"].items():
        for r in rows:
            key = (_coarse_vehicle(r["车辆种类"]), _coarse_use(r["使用性质"]))
            rate, prem = r.get("满期赔付率26"), r.get("签单保费26") or 0
            if rate is not None and prem:
                a = buckets.setdefault(key, [0.0, 0.0])
                a[0] += rate * prem
                a[1] += prem
    return {k: v[0] / v[1] for k, v in buckets.items() if v[1]}


def segment_decomposition(segments, baseline):
    out = {}
    for comp, v in segments.items():
        exp, cover = 0.0, 0.0
        detail = []
        for (energy, si), w in v["权重"].items():
            key = SEG_TO_VEH[si]
            rate = baseline.get(key)
            if rate is None:
                continue
            exp += w * rate
            cover += w
            detail.append((SEG_LABEL[si], energy, w, rate))
        out[comp] = {"结构预期赔付率": exp / cover if cover else None,
                     "覆盖权重": cover,
                     "明细": sorted(detail, key=lambda x: -x[2])}
    return out


def combined_claims(claims):
    """两险种汇总后的综合赔付率（件数/金额加权）。"""
    out = {}
    for comp, v in claims.items():
        q, c = v.get("交强险"), v.get("商业险")
        if not q or not c:
            continue
        prem = q["保费"] + c["保费"]
        earned = (q.get("满期保费") or 0) + (c.get("满期保费") or 0)
        paid_e = (q.get("已决赔款满期") or 0) + (c.get("已决赔款满期") or 0)
        pend_e = (q.get("未决赔款满期") or 0) + (c.get("未决赔款满期") or 0)
        out[comp] = {
            "保费": prem,
            # 2026-11-20 修正：改用两险源表官方出险率按签单件数加权，
            # 不再用报案件数÷签单件数（后者口径≠协会出险率，且与报告口径说明冲突）
            "综合出险率": ((q["出险率"] or 0) * (q["签单件数"] or 0)
                       + (c["出险率"] or 0) * (c["签单件数"] or 0)) / (q["签单件数"] + c["签单件数"])
            if (q["签单件数"] + c["签单件数"]) else None,
            "综合简单赔付率": (q["结案金额"] + c["结案金额"]) / prem if prem else None,
            "综合满期赔付率": (paid_e + pend_e) / earned if earned else None,
            "综合未决率": (q["未决件数"] + c["未决件数"]) / (q["报案件数"] + c["报案件数"])
            if (q["报案件数"] + c["报案件数"]) else None,
        }
    return out


# ---------------- 判断验证：四个独立交叉检验 ----------------

def verify_judgment(claims=None, combined=None, seg_dec=None, platform_data=None):
    """对「结构非主因、定价与理赔过程为主因」做多角度交叉验证。

    返回四个互相独立的检验：
      V1 结构解释力   —— 45 家横截面回归 R² + 残差排名
      V2 反事实替换   —— 分别替换未决/已决满期率，看满期赔付率变化
      V3 口径恒等分解 —— 简单赔付率 = 结案进度 × 案均 / 件均（精确恒等）
      V4 时间稳健性   —— 2025 → 2026 满期赔付率变化方向
    """
    if claims is None or combined is None:
        claims, _ = peer_claims()
    if combined is None:
        combined = combined_claims(claims)
    if seg_dec is None:
        if platform_data is None:
            platform_data = K.load(PLATFORM)
        seg_dec = segment_decomposition(segment_weights(), baseline_rates(platform_data))

    out = {"regression": {}, "residuals": [], "counterfactual": {},
           "identity": {}, "yoy": {}, "mature_split": {}}

    # V1 横截面回归
    names = [n for n in combined if n in seg_dec and seg_dec[n]["结构预期赔付率"] and n != "全省"]
    xs = [seg_dec[n]["结构预期赔付率"] for n in names]
    ys = [combined[n]["综合满期赔付率"] for n in names]
    if len(names) >= 3:
        mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
        sxx = sum((x - mx) ** 2 for x in xs)
        b = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / sxx if sxx else 0
        a0 = my - b * mx
        sst = sum((y - my) ** 2 for y in ys)
        sse = sum((y - (a0 + b * x)) ** 2 for x, y in zip(xs, ys))
        out["regression"] = {"n": len(names), "r2": 1 - sse / sst if sst else None,
                             "slope": b, "min_exp": min(xs), "max_exp": max(xs)}
    res = sorted(((n, combined[n]["综合满期赔付率"] - seg_dec[n]["结构预期赔付率"])
                  for n in names), key=lambda x: -x[1])
    out["residuals"] = [{"公司": n, "残差": v} for n, v in res]
    out["residual_rank"] = next((i + 1 for i, (n, _) in enumerate(res) if n == "国寿财险"), None)

    def _e(kind, key):
        return claims.get("国寿财险", {}).get(kind, {}).get(key) or 0

    me_e = _e("交强险", "满期保费") + _e("商业险", "满期保费")
    me_pe = _e("交强险", "已决赔款满期") + _e("商业险", "已决赔款满期")
    me_pn = _e("交强险", "未决赔款满期") + _e("商业险", "未决赔款满期")
    act = (me_pe + me_pn) / me_e if me_e else None
    out["mature_split"]["国寿财险"] = {"已决": me_pe / me_e, "未决": me_pn / me_e,
                                    "合计": act, "未决占比": me_pn / (me_pe + me_pn)}

    # V2 反事实：分别替换我司的未决 / 已决满期率为对标主体水平
    for n in TARGETS[1:] + ["全省"]:
        v = claims.get(n)
        if not v:
            continue
        e = sum((v[k].get("满期保费") or 0) for k in ("交强险", "商业险"))
        pe = sum((v[k].get("已决赔款满期") or 0) for k in ("交强险", "商业险"))
        pn = sum((v[k].get("未决赔款满期") or 0) for k in ("交强险", "商业险"))
        if not e:
            continue
        cf_pn = (me_pe + pn / e * me_e) / me_e
        cf_pe = (pe / e * me_e + me_pn) / me_e
        out["counterfactual"][n] = {
            "未决率": pn / e, "换未决后": cf_pn, "未决效应": cf_pn - act,
            "已决率": pe / e, "换已决后": cf_pe, "已决效应": cf_pe - act,
            "合计": (pe + pn) / e,
        }
        out["mature_split"][n] = {"已决": pe / e, "未决": pn / e,
                                  "合计": (pe + pn) / e, "未决占比": pn / (pe + pn)}

    # V3 恒等分解：简赔 = (结案/签单) × (结案金额/结案件数) ÷ (保费/签单)
    for n in TARGETS + ["全省"]:
        v = claims.get(n)
        if not v:
            continue
        q, c = v["交强险"], v["商业险"]
        pol = (q["签单件数"] or 0) + (c["签单件数"] or 0)
        clo = (q["结案件数"] or 0) + (c["结案件数"] or 0)
        paid = (q["结案金额"] or 0) + (c["结案金额"] or 0)
        prem = (q["保费"] or 0) + (c["保费"] or 0)
        if not (pol and clo and prem):
            continue
        simple = (q["简单赔付率"] * q["保费"] + c["简单赔付率"] * c["保费"]) / prem
        out["identity"][n] = {"结案进度": clo / pol, "案均赔款": paid / clo,
                              "件均保费": prem / pol, "简单赔付率": simple,
                              "恒等式复算": (clo / pol) * (paid / clo) / (prem / pol)}

    # V4 时间稳健性：2025 → 2026
    for n in TARGETS + ["全省"]:
        v = claims.get(n)
        if not v:
            continue
        e25 = sum((v[k].get("prev", {}).get("earned") or 0) for k in ("交强险", "商业险"))
        pe25 = sum((v[k].get("prev", {}).get("paid_earned") or 0) for k in ("交强险", "商业险"))
        pn25 = sum((v[k].get("prev", {}).get("pending_earned") or 0) for k in ("交强险", "商业险"))
        if e25:
            m25 = (pe25 + pn25) / e25
            m26 = combined[n]["综合满期赔付率"]
            out["yoy"][n] = {"2025": m25, "2026": m26, "变化": m26 - m25}
    return out
