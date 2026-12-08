# -*- coding: utf-8 -*-
"""从行协 C1/C3 原始 Excel 直出 freeman 版两个手机版页面（不依赖数据库）。

产出：
    河北财险单月全览_YYYYMM.html   全省/地市/县支 + 安责险/非农非车（template_full.html）
    三险县区查询_YYYYMM.html       县支明细查询（template.html）

数据口径与 freeman/mobile/build_static.py 完全一致：
    C1 公司 sheet  → 全省 45 主体（总/车/农/非农非车，当期/累计/同比）
    C1 各地市 sheet → 12 地市 × 45 主体
    C1 安责险列 179/180/181 → 全省 + 地市安责险
    C3 县支 sheet  → 160 真实县区 × 45 主体（排除合计/小计/其他）

用法：
    python freeman_excel.py --c1 数据/202610/C1xxx.xlsx --c3 数据/202610/C3xxx.xlsx \
        --period 202610 --out output/202610/branch/freeman
"""
from __future__ import annotations

import os
import re
import json
import argparse
from collections import defaultdict
from datetime import datetime

import pandas as pd

ROOT = os.path.dirname(os.path.abspath(__file__))
TPL_DIR = os.path.join(ROOT, "templates")

ME_KEYWORD = "中国人寿财产保险"
PEER_KEYWORDS = [
    ("中国人民财产保险", "人保财险"),
    ("中国平安财产保险", "平安产险"),
    ("中国太平洋财产保险", "太保产险"),
    ("中华联合财产保险", "中华财险"),
    ("太平财产保险", "太平财险"),
]
CITY_ORDER = ["石家庄市", "唐山市", "秦皇岛市", "邯郸市", "邢台市", "保定市",
              "张家口市", "承德市", "沧州市", "廊坊市", "衡水市", "雄安新区"]
SHEET_PREFIX = "财产险分险种业务统计月度报表-"

# C1 列位（0 基）：总计 / 车险 / 农业险 / 非农非车 / 安责险
C1_COLS = {
    "all":    (1, 2, 4),   # 注意 col3 是「应收保费」，同比在 col4
    "car":    (9, 10, 11),
    "agri":   (35, 36, 37),
    "noncar": (109, 110, 111),
}
AZ_COLS = (179, 180, 181)  # 安责险 当期 / 累计 / 同比

SHORT_NAMES = {
    "中国人民财产保险股份有限公司河北省分公司": "人保财险",
    "中国平安财产保险股份有限公司河北分公司": "平安产险",
    "中国太平洋财产保险股份有限公司河北分公司": "太保产险",
    "中华联合财产保险股份有限公司河北分公司": "中华财险",
    "中国人寿财产保险股份有限公司河北省分公司": "国寿财险",
    "阳光财产保险股份有限公司河北省分公司": "阳光产险",
    "燕赵财产保险股份有限公司河北分公司": "燕赵财险",
    "太平财产保险有限公司河北分公司": "太平财险",
    "中国大地财产保险股份有限公司河北分公司": "大地保险",
    "国任财产保险股份有限公司河北分公司": "国任财险",
    "华安财产保险股份有限公司河北分公司": "华安保险",
    "永安财产保险股份有限公司河北分公司": "永安保险",
    "大家财产保险有限责任公司河北分公司": "大家财险",
    "中路财产保险股份有限公司河北分公司": "中路财险",
    "华农财产保险股份有限公司河北省分公司": "华农财险",
    "英大泰和财产保险股份有限公司河北分公司": "英大财险",
    "珠峰财产保险股份有限公司石家庄中心支公司": "珠峰财险",
    "紫金财产保险股份有限公司河北分公司": "紫金财险",
    "合众财产保险股份有限公司河北分公司": "合众财险",
    "中煤财产保险股份有限公司河北分公司": "中煤财险",
    "永诚财产保险股份有限公司河北分公司": "永诚财险",
    "华泰财产保险有限公司河北省分公司": "华泰财险",
    "富德财产保险股份有限公司河北分公司": "富德财险",
    "中国出口信用保险公司河北分公司": "中国信保",
    "安华农业保险股份有限公司河北分公司": "安华农险",
    "中银保险有限公司河北分公司": "中银保险",
    "申能财产保险股份有限公司河北省分公司": "申能财险",
    "安盛天平财产保险有限公司河北分公司": "安盛天平",
    "鼎和财产保险股份有限公司河北分公司": "鼎和财险",
    "黄河财产保险股份有限公司石家庄中心支公司": "黄河财险",
    "利宝保险有限公司石家庄中心支公司": "利宝保险",
    "众诚汽车保险股份有限公司河北分公司": "众诚保险",
    "泰康在线财产保险股份有限公司河北服务中心": "泰康在线",
    "渤海财产保险股份有限公司河北分公司": "渤海财险",
    "安诚财产保险股份有限公司河北分公司": "安诚财险",
    "泰山财产保险股份有限公司河北分公司": "泰山财险",
    "恒邦财产保险股份有限公司河北分公司": "恒邦财险",
    "亚太财产保险有限公司河北分公司": "亚太财险",
    "锦泰财产保险股份有限公司河北分公司": "锦泰财险",
    "众安在线财产保险股份有限公司河北分公司": "众安在线",
    "建信财产保险有限公司河北分公司": "建信财险",
    "都邦财产保险股份有限公司河北分公司": "都邦财险",
    "安盟财产保险有限公司石家庄中心支公司": "安盟财险",
    "长江财产保险股份有限公司石家庄中支": "长江财险",
    "鑫安汽车保险股份有限公司唐山中心支公司": "鑫安保险",
}


def short_name(full: str) -> str:
    if full in SHORT_NAMES:
        return SHORT_NAMES[full]
    s = re.sub(r"(股份有限公司|有限公司).*$", "", full)
    return (s.replace("财产保险", "财险") or full)[:8]


def f2(v):
    try:
        return round(float(v), 2)
    except (TypeError, ValueError):
        return None


def sf(v):
    try:
        return 0.0 if pd.isna(v) else float(v)
    except (TypeError, ValueError):
        return 0.0


def nm(v) -> str:
    return "" if pd.isna(v) else str(v).strip()


def valid_company(c: str) -> bool:
    return bool(c) and "合计" not in c and "小计" not in c


def canon_region(short: str) -> str:
    for c in CITY_ORDER:
        if c.startswith(short):
            return c
    return short


def read_c1(path: str):
    """返回 (prov, city, sub)。

    prov: (公司, all_cur, all_acc, all_yoy, car_*, agri_*, noncar_*) 共 13 项
    city: (地市, 公司, total_cur, total_acc, car_cur, car_acc, agri_cur, agri_acc,
           noncar_cur, noncar_acc)
    sub:  (地市, 公司, "安责险", 当期, 累计, 同比)
    """
    xl = pd.ExcelFile(path)
    sheets = xl.sheet_names
    prov, city, sub = [], [], []

    def parse_rows(df, region=None):
        for i in range(4, len(df)):
            co = nm(df.iloc[i, 0])
            if not valid_company(co):
                continue
            r = df.iloc[i].tolist()
            c, a, y = {}, {}, {}
            for cat, (cc, ca, cy) in C1_COLS.items():
                c[cat], a[cat], y[cat] = f2(r[cc]) or 0.0, f2(r[ca]) or 0.0, f2(r[cy])
            az_cur, az_acc, az_yoy = f2(r[AZ_COLS[0]]) or 0.0, f2(r[AZ_COLS[1]]) or 0.0, f2(r[AZ_COLS[2]])
            if region is None:
                prov.append((co, c["all"], a["all"], y["all"], c["car"], a["car"], y["car"],
                             c["agri"], a["agri"], y["agri"], c["noncar"], a["noncar"], y["noncar"]))
                sub.append(("全省", co, "安责险", az_cur, az_acc, az_yoy))
            else:
                city.append((region, co, c["all"], a["all"], c["car"], a["car"],
                             c["agri"], a["agri"], c["noncar"], a["noncar"],
                             y["all"], y["car"], y["agri"], y["noncar"]))
                sub.append((region, co, "安责险", az_cur, az_acc, az_yoy))

    parse_rows(pd.read_excel(path, sheet_name=sheets[0], header=None))
    for sn in sheets:
        if sn == sheets[0] or not sn.startswith(SHEET_PREFIX):
            continue
        region = canon_region(sn.split("-", 1)[1])
        if region == "地市":
            continue
        parse_rows(pd.read_excel(path, sheet_name=sn, header=None), region)

    if not prov:
        raise ValueError("C1 公司表未解析到主体数据")
    print(f"  C1: 全省 {len(prov)} 主体 / 地市 {len(set(r[0] for r in city))} 个 / "
          f"子项 {len(sub)} 条")
    return prov, city, sub


def read_c3(path: str):
    """返回 rows: (地市, 县区, 公司, total_acc, total_cur, car_acc, car_cur,
                    agri_acc, agri_cur, noncar_acc, noncar_cur)"""
    df = pd.read_excel(path, header=None)
    rows = []
    for i in range(4, len(df)):
        r = df.iloc[i].tolist()
        co, city, county = nm(r[0]), nm(r[1]), nm(r[2])
        if not valid_company(co) or not city or not county:
            continue
        if "合计" in county or "小计" in county or county == "其他":
            continue
        rows.append((city, county, co,
                     sf(r[4]), sf(r[3]),      # 整体 累计 / 当期
                     sf(r[6]), sf(r[5]),      # 车险 累计 / 当期
                     sf(r[8]), sf(r[7]),      # 农险 累计 / 当期
                     sf(r[16]), sf(r[15])))   # 非农非车 累计 / 当期
    if not rows:
        raise ValueError("C3 县支表未解析到数据")
    print(f"  C3: {len(set((r[0], r[1]) for r in rows))} 个县区 / "
          f"{len(set(r[2] for r in rows))} 家主体 / {len(rows)} 行")
    return rows


def build_data(prov, city, sub, cr, period: str) -> dict:
    """构造与 freeman build_static.py 完全一致的 DATA。"""
    # ---------- 全省 ----------
    p_comps = [r[0] for r in prov]
    p_id = {c: i for i, c in enumerate(p_comps)}
    n_p = len(p_comps)
    pc = {"comps": [short_name(c) for c in p_comps], "cur": {}, "acc": {}, "yoy": {}}
    for idx, cat in enumerate(["all", "car", "agri", "noncar"]):
        k = 1 + idx * 3
        pc["cur"][cat] = [r[k] for r in prov]
        pc["acc"][cat] = [r[k + 1] for r in prov]
        pc["yoy"][cat] = [r[k + 2] for r in prov]
    pc["cur"]["az"] = [0.0] * n_p
    pc["acc"]["az"] = [0.0] * n_p
    pc["yoy"]["az"] = [None] * n_p
    pc["yoy"]["noncarC1"] = pc["yoy"]["noncar"]
    for rg, co, _sub, cv, av, yv in sub:
        if rg != "全省" or co not in p_id:
            continue
        i = p_id[co]
        pc["cur"]["az"][i] = cv
        pc["acc"]["az"][i] = av
        pc["yoy"]["az"][i] = f2(yv)
    pc["meIdx"] = next((i for i, c in enumerate(p_comps) if ME_KEYWORD in c), None)
    if pc["meIdx"] is None:
        raise ValueError("C1 全省表未找到我司（中国人寿财产保险）")
    pc["peers"] = {}
    for kw, label in PEER_KEYWORDS:
        hit = next((i for i, c in enumerate(p_comps) if kw in c), None)
        if hit is not None:
            pc["peers"][label] = hit

    # ---------- 地市 ----------
    order = {n: i for i, n in enumerate(CITY_ORDER)}
    city_names = sorted({r[0] for r in city}, key=lambda n: order.get(n, 99))
    city_id = {n: i for i, n in enumerate(city_names)}
    c_comps = sorted({r[1] for r in city})
    c_id = {c: i for i, c in enumerate(c_comps)}
    n_c, n_city = len(c_comps), len(city_names)
    cc = {"cities": city_names, "comps": [short_name(c) for c in c_comps],
          "cur": {}, "acc": {}, "yoy": {}}
    for cat in ["all", "car", "agri", "noncar", "az"]:
        cc["cur"][cat] = [[0.0] * n_c for _ in range(n_city)]
        cc["acc"][cat] = [[0.0] * n_c for _ in range(n_city)]
        cc["yoy"][cat] = [[None] * n_c for _ in range(n_city)]
    for row in city:
        rg, co = row[0], row[1]
        t_cv, t_av, c_cv, c_av, a_cv, a_av, n_cv, n_av = row[2:10]
        t_y, c_y, a_y, n_y = row[10:14]
        ci, i = city_id[rg], c_id[co]
        vals = {"all": (t_cv, t_av, t_y), "car": (c_cv, c_av, c_y),
                "agri": (a_cv, a_av, a_y), "noncar": (n_cv, n_av, n_y)}
        for cat, (v, a, yv) in vals.items():
            cc["cur"][cat][ci][i] = v
            cc["acc"][cat][ci][i] = a
            cc["yoy"][cat][ci][i] = f2(yv)
    for rg, co, _sub, cv, av, yv in sub:
        if rg == "全省" or rg not in city_id or co not in c_id:
            continue
        ci, i = city_id[rg], c_id[co]
        cc["cur"]["az"][ci][i] = cv
        cc["acc"]["az"][ci][i] = av
        cc["yoy"]["az"][ci][i] = f2(yv)
    cc["meIdx"] = next((i for i, c in enumerate(c_comps) if ME_KEYWORD in c), None)
    cc["peers"] = {}
    for kw, label in PEER_KEYWORDS:
        hit = next((i for i, c in enumerate(c_comps) if kw in c), None)
        if hit is not None:
            cc["peers"][label] = hit

    # ---------- 县支 ----------
    county_pairs = sorted({(r[0], r[1]) for r in cr},
                          key=lambda p: (order.get(p[0], 99), p[1]))
    county_id = {p: i for i, p in enumerate(county_pairs)}
    ct_city_names = sorted({r[0] for r in cr}, key=lambda n: order.get(n, 99))
    ct_city_id = {n: i for i, n in enumerate(ct_city_names)}
    counties = [{"c": ct_city_id[c], "n": ct} for c, ct in county_pairs]
    companies = sorted({r[2] for r in cr})
    comp_id = {c: i for i, c in enumerate(companies)}
    me_i = next((comp_id[r[2]] for r in cr if ME_KEYWORD in r[2]), None)
    if me_i is None:
        raise ValueError("C3 县支表未找到我司（中国人寿财产保险）")

    flat = []
    for r in cr:
        flat.append([ct_city_id[r[0]], county_id[(r[0], r[1])], comp_id[r[2]]] +
                    [round(x, 2) for x in r[3:11]])
    idx_city = [x[0] for x in flat]
    idx_county = [x[1] for x in flat]
    idx_comp = [x[2] for x in flat]
    vals = [[x[3 + k] for x in flat] for k in range(8)]

    peer_i = {}
    for kw, label in PEER_KEYWORDS:
        hit = next((i for i, c in enumerate(companies) if kw in c), None)
        if hit is not None:
            peer_i[label] = hit

    n_county = len(counties)
    company_names = [short_name(c) for c in companies]
    county_stats, peer_stats = {}, {}
    for key in ["all", "car", "agri", "noncar"]:
        base = ["all", "car", "agri", "noncar"].index(key) * 2
        acc = vals[base]
        prem, county_total, county_my = defaultdict(dict), defaultdict(float), defaultdict(float)
        for i in range(len(flat)):
            p = acc[i]
            if p <= 0:
                continue
            cid, pid = idx_county[i], idx_comp[i]
            prem[cid][pid] = p
            county_total[cid] += p
            if pid == me_i:
                county_my[cid] = p
        for cid in range(n_county):
            total = county_total.get(cid, 0.0)
            my_p = county_my.get(cid, 0.0)
            ranked = sorted(prem.get(cid, {}).items(), key=lambda kv: -kv[1])
            ranks, prev_v, prev_r = {}, None, None
            for pos, (pid, v) in enumerate(ranked):
                ranks[pid] = prev_r if v == prev_v else pos + 1
                prev_v, prev_r = v, ranks[pid]
            my_rank = ranks.get(me_i) if my_p > 0 else None
            my_share = round(my_p / total * 100, 2) if total > 0 and my_p > 0 else 0.0
            top3 = [[company_names[cid2], round(p / total * 100, 1) if total else 0]
                    for cid2, p in ranked[:3]]
            county_stats[f"{key}|{cid}"] = {
                "t": round(total, 1), "m": round(my_p, 1), "s": my_share,
                "r": my_rank, "c": len(ranked), "b": top3,
            }
        for peer_label, pid in peer_i.items():
            lead = behind = same_share = both = 0
            diff_sum = 0.0
            gaps = []
            for cid in range(n_county):
                total = county_total.get(cid, 0.0)
                if total <= 0:
                    continue
                my_p = county_my.get(cid, 0.0)
                pp = prem.get(cid, {}).get(pid, 0.0)
                if my_p <= 0 or pp <= 0:
                    continue
                both += 1
                my_s, pp_s = my_p / total * 100, pp / total * 100
                d = my_s - pp_s
                diff_sum += d
                if d > 0.01:
                    lead += 1
                elif d < -0.01:
                    behind += 1
                else:
                    same_share += 1
                gaps.append((round(d, 1), counties[cid]["n"], round(my_s, 1),
                             round(pp_s, 1), counties[cid]["c"]))
            avg = round(diff_sum / both, 1) if both else 0.0
            st = {"lead": lead, "behind": behind, "same": same_share, "both": both,
                  "avg": avg, "win": round(lead / both * 100, 1) if both else 0.0}
            if key == "all":
                st["worst"] = [{"n": w[1], "d": w[0], "me": w[2], "p": w[3]}
                               for w in sorted(gaps, key=lambda x: x[0])[:5]]
                st["best"] = [{"n": w[1], "d": w[0], "me": w[2], "p": w[3]}
                              for w in sorted(gaps, key=lambda x: -x[0])[:5]]
            peer_stats.setdefault(peer_label, {})[key] = st

    y, m = int(period[:4]), int(period[4:6])
    return {
        "month": period,
        "monthLabel": f"{y}年{m}月",
        "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "me": short_name(companies[me_i]),
        "pc": pc, "cc": cc,
        "cities": ct_city_names, "counties": counties, "companies": company_names,
        "idx": {"city": idx_city, "county": idx_county, "company": idx_comp},
        "vals": vals, "stats": county_stats, "peers": peer_stats,
    }


def render(data: dict, template: str, out: str):
    with open(os.path.join(TPL_DIR, template), encoding="utf-8") as f:
        tpl = f.read()
    if "/*__DATA__*/" not in tpl:
        raise ValueError(f"模板 {template} 缺少 /*__DATA__*/ 占位符")
    html = tpl.replace("/*__DATA__*/",
                       json.dumps(data, ensure_ascii=False, separators=(",", ":")))
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"  已生成 {os.path.basename(out)} ({os.path.getsize(out) / 1024:.0f} KB)")
    return out


def generate(c1_path: str, c3_path: str, period: str, outdir: str):
    print(f"[freeman-Excel] {period} 开始生成")
    prov, city, sub = read_c1(c1_path)
    cr = read_c3(c3_path)
    data = build_data(prov, city, sub, cr, period)
    p1 = render(data, "template_full.html",
                os.path.join(outdir, f"河北财险单月全览_{period}.html"))
    p2 = render(data, "template.html",
                os.path.join(outdir, f"三险县区查询_{period}.html"))
    print(f"[freeman-Excel] 完成：全省 {len(data['pc']['comps'])} 主体 / "
          f"地市 {len(data['cc']['cities'])} / 县区 {len(data['counties'])}")
    return p1, p2


def main():
    ap = argparse.ArgumentParser(description="C1/C3 Excel → freeman 版两页面（无需数据库）")
    ap.add_argument("--c1", required=True, help="C1 分险种月报 xlsx")
    ap.add_argument("--c3", required=True, help="C3 县支机构月报 xlsx")
    ap.add_argument("--period", required=True, help="期号 YYYYMM")
    ap.add_argument("--out", required=True, help="输出目录")
    a = ap.parse_args()
    generate(a.c1, a.c3, a.period, a.out)


if __name__ == "__main__":
    main()
