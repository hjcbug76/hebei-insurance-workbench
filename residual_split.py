# -*- coding: utf-8 -*-
"""残差拆分：把"结构预期之外的赔付"分为风险端与价格端，并标注可识别边界。

理论：简单赔付率 = (报案/签单) × (结案金额/报案) ÷ (保费/签单)
                  =   出险频率   ×    案均赔款    ÷    件均保费
其中：
  - 频率、案均 = 风险端（含风险筛选 + 结案/未决估计）
  - 件均保费  = 价格端（含定价水平 + 车型结构）
严格区分"风险筛选不足"与"价格不足"需要按风险单位分层的数据（见 DATA_NEEDS）。
本模块用对数分解给出可识别的近似边界，不做超出数据的推断。
"""
from __future__ import annotations

import math

import claims_data as K
import claims_drivers as D

DATA_NEEDS = [
    ("风险筛选不足", "逐单风险分层", "每张保单的车型/车龄/使用性质/NCD等级/历史出险次数/自主定价系数",
     "现有数据只有公司级汇总与定价系数均值，无法判断是选了高风险客户还是定价没覆盖"),
    ("价格不足", "同风险的价格对标", "同一车型×车龄×出险记录分层下，我司与同业的件均保费/折扣分布",
     "现有件均保费混合了车型结构差异，不能直接等同于定价水平"),
    ("未决提转", "准备金进展", "按月/按事故年的未决件数与金额、结案进展三角、准备金评估口径",
     "现有只有时点未决金额，无法区分是低估、积压还是正常提转"),
]


def split(platform_path=None):
    pl = K.load(platform_path or K._find(K.DEFAULT_BASE, "*平台运行情况*.xlsx"))
    claims, pl = D.peer_claims(data=pl)
    base = claims["全省"]
    b_pol = (base["交强险"]["签单件数"] or 0) + (base["商业险"]["签单件数"] or 0)
    b_rep = (base["交强险"]["报案件数"] or 0) + (base["商业险"]["报案件数"] or 0)
    b_paid = (base["交强险"]["结案金额"] or 0) + (base["商业险"]["结案金额"] or 0)
    b_prem = (base["交强险"]["保费"] or 0) + (base["商业险"]["保费"] or 0)
    b = {"频率": b_rep / b_pol, "案均": b_paid / b_rep, "件均": b_prem / b_pol,
         "简赔": (base["交强险"]["简单赔付率"] * base["交强险"]["保费"]
                 + base["商业险"]["简单赔付率"] * base["商业险"]["保费"]) / b_prem}

    out = {}
    for n in D.TARGETS + ["全省"]:
        v = claims[n]
        q, c = v["交强险"], v["商业险"]
        pol = (q["签单件数"] or 0) + (c["签单件数"] or 0)
        rep = (q["报案件数"] or 0) + (c["报案件数"] or 0)
        paid = (q["结案金额"] or 0) + (c["结案金额"] or 0)
        prem = (q["保费"] or 0) + (c["保费"] or 0)
        simple = (q["简单赔付率"] * q["保费"] + c["简单赔付率"] * c["保费"]) / prem
        cur = {"频率": rep / pol, "案均": paid / rep, "件均": prem / pol, "简赔": simple}
        lf = math.log(cur["频率"] / b["频率"]) * 100
        la = math.log(cur["案均"] / b["案均"]) * 100
        lp = -math.log(cur["件均"] / b["件均"]) * 100
        out[n] = {
            "指标": cur,
            "频率效应%": lf, "案均效应%": la, "件均效应%": lp,
            "风险端%": lf + la, "价格端%": lp,
            "简赔差pp": (simple - b["简赔"]) * 100,
        }
    return out


if __name__ == "__main__":
    r = split()
    print(f"{'主体':<12}{'简赔差':>9}{'风险端':>9}{'价格端':>9}   (频率 / 案均 / -件均)")
    for n in D.TARGETS:
        v = r[n]
        print(f"{D.DISPLAY[n]:<12}{v['简赔差pp']:+8.2f}pp{v['风险端%']:+8.2f}%{v['价格端%']:+8.2f}%"
              f"   ({v['频率效应%']:+.1f} / {v['案均效应%']:+.1f} / {v['件均效应%']:+.1f})")
    print("\n数据需求：")
    for topic, name, fields, why in DATA_NEEDS:
        print(f"  [{topic}] {name}: {fields}\n      原因: {why}")
