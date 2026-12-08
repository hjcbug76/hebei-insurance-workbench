# -*- coding: utf-8 -*-
"""理赔专项分析报告（独立交付，暂不并入月度主报告）。

复用主报告的米白/深蓝/金色版式；数据全部来自平台运行表的理赔字段。
用法：python claims_report.py [--platform X.xlsx] [--outdir output/理赔专项分析_202610]
"""
from __future__ import annotations

import argparse
import os
import re
from datetime import datetime, timedelta

import pandas as pd

import claims_data as K
import claims_drivers as D
import residual_split as RS
import coverage_audit as CA
import caliber_check as CC
import html_report as H


EXTRA_CSS = r"""
.diff-bad{color:var(--danger);font-weight:700}.diff-good{color:var(--ok);font-weight:700}
.note{font-size:.82rem;color:var(--muted);margin:8px 0 20px}
.rank-no{font-family:Consolas,monospace;color:var(--muted)}
.hl{background:#FBF3DA}
"""


def _p(v, d=2):
    return "—" if v is None or v != v else f"{v * 100:.{d}f}%"


def _dp(a, b, d=2):
    """差：a - b（百分点）"""
    if a is None or b is None or a != a or b != b:
        return "—"
    x = (a - b) * 100
    cls = "diff-bad" if x > 0 else ("diff-good" if x < 0 else "")
    return f"<span class='{cls}'>{x:+.{d}f}pp</span>"


def _money(v, unit="亿"):
    if v is None:
        return "—"
    return f"{v / (1e8 if unit == '亿' else 1e4):,.2f}"


def _v(v, d=2):
    return "—" if v is None or v != v else f"{v:,.{d}f}"


def _ranked(companies, metric, reverse=True):
    vals = [c for c in companies if c.get(metric) is not None and c[metric] == c[metric]]
    return sorted(vals, key=lambda r: (-r[metric] if reverse else r[metric]))


def build_model(data):
    R = {"source": data["source"], "interval": data["interval"], "kinds": {}, "tables": {}}
    for kind, b in data["kinds"].items():
        comp = [K.derived(r) for r in b["companies"]]
        mk = K.derived(b["market"])
        me = next((r for r in comp if r["公司"] == K.ME), None)
        if not me:
            continue
        ranks = {}
        for m in ("满期赔付率", "简单赔付率", "出险率", "days_avg"):
            order = _ranked(comp, m)
            ranks[m] = (next((i + 1 for i, r in enumerate(order) if r["公司"] == K.ME), None), len(order))
        R["kinds"][kind] = {"market": mk, "me": me, "companies": comp, "ranks": ranks}

    # 综合口径（交强 + 商业）
    def agg(r):
        return {k: (r.get(k) or 0) for k in ("policies", "premium", "earned", "report", "register",
                                             "close", "zero", "paid", "pending_cnt", "pending_amt",
                                             "paid_earned", "pending_earned", "days_total", "close_cnt")}
    tot = {}
    for who in ("me", "market"):
        items = [R["kinds"][k][who] for k in ("交强险", "商业险") if k in R["kinds"]]
        a = agg(items[0])
        for it in items[1:]:
            b2 = agg(it)
            for k in a:
                a[k] += b2[k]
        a["简单赔付率"] = a["paid"] / a["premium"] if a["premium"] else None
        a["满期赔付率"] = ((a["paid_earned"] + a["pending_earned"]) / a["earned"]
                        if a["earned"] else None)
        # 2026-11-20 修正：协会源表「出险率」为直给字段（分母为报案车辆口径，
        # 不等同于报案件数÷签单件数）。综合口径不存在官方字段，改用两险源表
        # 出险率按签单件数加权派生，避免与单险种直给值及口径说明自相矛盾。
        wp = sum((it.get("出险率") or 0) * (it.get("policies") or 0) for it in items)
        sp = sum((it.get("policies") or 0) for it in items)
        a["出险率"] = wp / sp if sp else None
        a["结案率"] = a["close"] / a["report"] if a["report"] else None
        a["零结占比"] = a["zero"] / a["close"] if a["close"] else None
        a["案均未决"] = a["pending_amt"] / a["pending_cnt"] if a["pending_cnt"] else None
        a["支付周期"] = a["days_total"] / a["report"] if a["report"] else None
        tot[who] = a
    R["total"] = tot

    # 地市诊断：每个地市段的我司行与当地合计行
    city = []
    for kind, b in data["kinds"].items():
        d, c = b["raw"], b["col"]
        for name, rows, ti in b["segments"]:
            if name in ("河北省", "其他"):
                continue
            me_i = [i for i in rows if K._s(d.iat[i, c["company"]]) == K.ME]
            if not me_i:
                continue
            me, mk = K.derived(K._rec(d, me_i[0], c)), K.derived(K._rec(d, ti, c))
            city.append({"险种": kind, "地市": name, "我司出险率": me["出险率"],
                         "当地出险率": mk["出险率"], "出险差": (me["出险率"] or 0) - (mk["出险率"] or 0),
                         "我司赔付率": me["简单赔付率"], "当地赔付率": mk["简单赔付率"],
                         "赔付差": (me["简单赔付率"] or 0) - (mk["简单赔付率"] or 0),
                         "我司保费": me["premium"], "当地保费": mk["premium"]})
    R["tables"]["city"] = city

    # 车型赔付（全省，2025 vs 2026）
    cartype = []
    for kind, rows in data["cartype"].items():
        for r in rows:
            r2 = dict(r)
            r2["险种"] = kind
            r2["满期赔付率变化"] = ((r["满期赔付率26"] - r["满期赔付率25"])
                            if r.get("满期赔付率26") is not None and r.get("满期赔付率25") is not None else None)
            cartype.append(r2)
    R["tables"]["cartype"] = cartype
    return R


# ==================== 数据需求字段清单（报告第19.8节与Excel共用，2026-11-20）====================
# 每项：code / name / tip(口径陷阱) / fields[字段名,类型格式,口径说明,必需性,能回答什么] / analysis
DATA_REQUEST_FIELDS = [
    dict(code="A档·本单位可提取", name="未决发展三角（P0，本单位系统）",
         tip="一张三角形必须有多期观察时点：只导出一次当前时点，三角就只有一列，算不出进展因子。"
             "请优先给已整理好的二维三角（行＝事故月，列＝各进展月的累计已决/累计未决），"
             "或给最近 12–24 个<b>每月末快照</b>。分交强/商业两张，时间口径对齐 2026-01-01 起。",
         fields=[
             ["事故年月 accident_month", "YYYY-MM", "出险发生月，三角的行轴", "必需", "构造事故月进展三角"],
             ["观察时点 snapshot_date", "日期", "数据快照日，如 2026-10-31", "必需", "区分不同评估时点"],
             ["进展月 dev_month", "整数 0,1,2…", "距事故月的自然月数，三角列轴", "必需", "算已决/未决进展因子"],
             ["累计已决赔款 paid_cum", "金额(元)", "截至该进展月的累计已决", "必需", "链梯法估最终赔款"],
             ["累计未决赔款 outstanding_cum", "金额(元)", "该时点未决准备金估计", "必需", "IBNR 与准备金充足性"],
             ["累计发生赔款 incurred_cum", "金额(元)", "已决＋未决，可派生", "可选", "发生三角交叉验证"],
             ["累计报案件数 reported_cum", "件数", "截至该进展月累计报案", "可选", "估已发生未报案 IBNR"],
             ["累计结案件数 closed_cum", "件数", "截至该进展月累计结案", "可选", "结案成熟度"],
             ["险种 kind", "交强/商业", "两险种提转规律不同，分别做三角", "必需", "分险种诊断"],
             ["分域 dimension", "全省/地市", "可按下钻定位异常地市", "可选", "未决异常定位"],
         ],
         analysis="① 链梯法估各事故月最终赔款与 IBNR；② 判断我司未决率 12.8%（六家最高）是正常提转中还是异常积压；"
                  "③ 把第13章反事实里「未决贡献约一半」从横截面对标升级为时间维度的准备金评估。"),
    dict(code="B档·需行业", name="公司×车型×使用性质×新能源 出险交叉表（P0）",
         tip="协会「出险率」分母是<b>报案车辆（两次以内出险、去重）</b>，既不是签单件数也不是报案件数。"
             "现有平台车型表只有「已决件数＋赔付率」，没有报案件数/报案车辆，所以分车型出险率只能靠这张表。"
             "建议报案车辆数与报案件数两个分母口径都要。",
         fields=[
             ["公司标识 company", "我司 GPIC＋5 家对标", "需含人保/太保/平安/阳光/中华", "必需", "同业对标"],
             ["险种 kind", "交强/商业", "分险种", "必需", "两险种分别定位"],
             ["车辆种类 vehicle_type", "标准车型分类", "六座以下客车等，与平台车型表一致", "必需", "替代车型表缺失"],
             ["使用性质 use", "营业/非营业", "与现有车型表口径一致", "必需", "区分营业风险"],
             ["新能源标志 new_energy", "是/否", "关键分层维度", "必需", "验证新能源影响"],
             ["签单件数 policy_cnt", "件数", "出险率分母之一", "必需", "算报案频次"],
             ["报案件数 report_cnt", "件数", "建议含/不含零结分别给", "必需", "出险率分子"],
             ["报案车辆数 report_vehicle_cnt", "辆(去重)", "协会出险率真实分母", "强烈建议", "算协会口径出险率"],
             ["官方出险率 freq_rate", "%", "若行业直接给，省去口径争议", "可选", "直接对标"],
             ["签单保费 premium", "元", "算分车型保费权重", "可选", "结构归因"],
             ["满期赔付率 mature_rate", "%", "分车型赔付率对标", "可选", "结构预期校准"],
         ],
         analysis="定位我司高出险集中在哪些车型×使用性质×新能源组合；把第14章「频率效应 +14.09%」拆到车型层面；"
                  "验证是否新能源/营业货车等高风险车型占比所致（现有数据只能看保费权重，看不到分车型出险率）。"),
    dict(code="C档·本单位/行业", name="逐案明细（P1，拆案/周期/人伤验证）",
         tip="<b>事故号与 VIN 是「拆分报案」能否验证的关键</b>——没有这两个字段，同一次事故拆成多案在汇总表里永远看不出来。"
             "人伤标志与赔款现报表完全没有，只能靠逐案。建议提供脱敏数据（VIN/车牌可哈希）。",
         fields=[
             ["报案号 claim_id", "唯一编码", "逐案主键", "必需", "案件唯一标识"],
             ["事故号 accident_id", "同事故关联键", "同一次事故多次报案共用", "核心", "拆分报案识别"],
             ["VIN/车牌 vin", "标的唯一标识", "可哈希脱敏", "核心", "同车多次出险/拆案"],
             ["保单号 policy_id", "编码", "关联承保风险因子", "可选", "风险分层"],
             ["出险日期 loss_date", "日期", "事故月三角行轴", "必需", "三角/人伤判断"],
             ["报案日期 report_date", "日期", "结案周期起点", "必需", "计算报案→结案周期"],
             ["立案日期 register_date", "日期", "立案时效", "可选", "立案进度"],
             ["结案日期 close_date", "日期", "结案周期终点", "必需", "真实结案周期分布"],
             ["结案金额 paid_amt", "金额(元)", "小额了结与案均分布", "必需", "金额结构验证"],
             ["零结标志 zero_flag", "是/否", "与汇总表零结口径对齐", "必需", "零结构验证"],
             ["结案状态 status", "正常/零结/注销/未决", "流程分析", "必需", "流程还原"],
             ["未决金额 reserve", "金额(元)", "个案准备金", "可选", "未决低估验证"],
             ["人伤标志/人伤赔款 injury", "是/否＋金额", "现报表完全缺失", "建议", "人伤影响"],
             ["支付日期/金额 pay", "日期＋金额", "支付周期", "可选", "支付时效"],
             ["车型/使用性质/新能源", "分类", "结构下钻", "建议", "结构归因"],
             ["车龄/NCD/自主定价系数", "数值/等级", "风险分层", "建议", "风险vs价格拆分"],
         ],
         analysis="① 同事故号多报案→拆案率；② 报案→结案日期分布→真实结案周期（替代只有案均的局限）；"
                  "③ 结案金额直方图→是否卡在 2000/5000/10000 阈值下的小额集中；④ 人伤案占比与案均→解释人伤是否推高案均"
                  "（注意现案均反而低于全省，需查明）；⑤ 个案准备金 vs 最终结案→未决低估验证。"),
    dict(code="D档·需行业", name="同风险分层件均保费与折扣对标（P1）",
         tip="至少要「车型×车龄×NCD」三维分层，且最好有<b>基准纯风险保费</b>，"
             "否则件均保费差异仍混入风险结构，回答不了「是选了高风险客户，还是价格没覆盖」。"
             "现有主表只有自主定价系数均值，无分布。",
         fields=[
             ["公司 company", "我司＋对标", "同业对标", "必需", "横向比较"],
             ["风险层标签 risk_layer", "车型×车龄档×NCD档×新能源×使用性质", "控制风险差异的核心", "必需", "剥离风险结构"],
             ["分层签单件数 policy_cnt", "件数", "各层样本量", "必需", "加权与显著性"],
             ["分层件均保费 avg_premium", "元", "价格端核心", "必需", "价格水平对标"],
             ["基准/纯风险保费 base_premium", "元", "剥离风险差异关键", "核心", "判断定价是否覆盖风险"],
             ["平均折扣率 discount", "%", "折扣水平", "建议", "价格细度"],
             ["自主定价系数均值及分布 pricing_coef", "数值＋分布", "主表仅有均值", "建议", "定价自由度利用"],
             ["分层出险率 freq_rate", "%", "风险端", "必需", "风险筛选判断"],
             ["分层案均赔款 avg_severity", "元", "案均风险", "建议", "风险端细分"],
         ],
         analysis="把第14章价格端 +1.26% 从「混有车型结构的粗略边界」升级为「同风险下真实价格差」："
                  "若同层我司件均显著低→定价不足；若件均相当但出险率高→风险筛选不足。"),
]


# ==================== 指标计算公式清单（报告与手机版共用，2026-11-20）====================
# 每项：[指标名, 公式, 数据来源/性质, 说明]
METRIC_FORMULAS = [
    ("一、协会官方直给指标（源表单列，未加工）", None, None, None),
    ("出险率", "源表直给（分母为报案车辆，含两次以内出险去重）", "官方", "交强/商业分险种；描述「多少车出险」"),
    ("简单赔付率", "源表直给（结案金额 ÷ 签单保费口径）", "官方", "反映当期结案赔付与保费关系"),
    ("满期赔付率", "（已决赔款满期 ＋ 未决赔款满期）÷ 满期保费", "官方", "取源表 2026 年列，评价承保质量"),
    ("案均结案金额", "源表直给（非零结案件案均结案金额）", "官方", "不含零结案件的单个已决案均"),
    ("案均报案支付周期", "源表直给（报案支付周期合计 ÷ 案件数）", "官方", "交强=两千及以下、商业=万元/五千及以下分档"),
    ("二、派生比率（由源表件数/金额汇总计算）", None, None, None),
    ("结案率", "结案件数 ÷ 报案件数", "派生", "衡量报案的结案进度"),
    ("立案率", "立案件数 ÷ 报案件数", "派生", "衡量报案转立案比例"),
    ("零结占比", "零结案件数 ÷ 结案件数", "派生", "商业取零结案件数列；交强取对应列"),
    ("未决率", "未决件数 ÷ 报案件数", "派生", "衡量未结案件存量"),
    ("未决金额占比", "未决金额 ÷（未决金额 ＋ 结案金额）", "派生", "衡量赔款中尚未支付的比例"),
    ("案均未决", "未决金额 ÷ 未决件数", "派生", "单个未决案件的估损水平"),
    ("件均保费", "签单保费 ÷ 签单件数", "派生", "平均每张保单保费"),
    ("报案频次", "报案件数 ÷ 签单件数", "派生", "协会出险率之外的另一口径，用于恒等式"),
    ("三、两险加权综合指标（本报告自定义汇总，非协会字段）", None, None, None),
    ("综合简单赔付率", "(交强结案金额＋商业结案金额) ÷ (交强保费＋商业保费)", "加权", "分子分母加总重算，等价按保费加权，非算术平均"),
    ("综合满期赔付率", "(交强已决满期＋商业已决满期＋交强未决满期＋商业未决满期) ÷ (交强满期保费＋商业满期保费)", "加权", "分子分母加总重算，等价按满期保费加权"),
    ("综合出险率", "(交强出险率×交强签单件数＋商业出险率×商业签单件数) ÷ (交强签单件数＋商业签单件数)", "加权", "两险官方出险率按签单件数加权，派生非协会字段"),
    ("综合未决率", "(交强未决件数＋商业未决件数) ÷ (交强报案件数＋商业报案件数)", "加权", "分子分母加总重算"),
    ("四、结构评估指标（本报告自定义分析指标，非官方口径）", None, None, None),
    ("结构预期赔付率", "Σ(公司各业务板块保费权重 × 全省该板块满期赔付率)", "自定义", "用主表 5 类板块权重 × 平台全省车型赔付率，反推「按结构本该赔多少」"),
    ("结构残差", "实际综合满期赔付率 − 结构预期赔付率", "自定义", "衡量承保结构之外的赔付；残差越大说明结构越解释不了"),
    ("横截面回归 R²", "OLS 回归：因变量=综合满期赔付率，自变量=结构预期赔付率；R²=1−SSE/SST", "自定义", "量化「业务结构」能解释多少赔付率差异，R² 低=结构解释力弱"),
    ("五、残差分解指标（本报告自定义，基于数学恒等式）", None, None, None),
    ("简单赔付率恒等式", "简赔率 ＝ 报案频次 × 案均赔款 ÷ 件均保费（精确恒等）", "恒等式", "案均赔款=结案金额÷报案件数，件均保费=保费÷签单件数"),
    ("频率效应", "ln(我司报案频次 ÷ 全省报案频次) × 100", "自定义", "对数分解项，正值=频次高于全省"),
    ("案均效应", "ln(我司案均赔款 ÷ 全省案均赔款) × 100", "自定义", "对数分解项，正值=案均高于全省"),
    ("件均效应（价格端）", "−ln(我司件均保费 ÷ 全省件均保费) × 100", "自定义", "对数分解项取负，正值=件均低于全省(价格偏低)"),
    ("风险端", "频率效应 ＋ 案均效应", "自定义", "高频+高案均归为风险端；注意案均含未决估计影响"),
    ("价格端", "件均效应", "自定义", "件均保费含车型结构，非纯定价水平"),
    ("简赔差", "我司简单赔付率 − 全省简单赔付率", "派生", "对数分解对象，其幅度≈风险端+价格端的对数合计"),
    ("六、反事实检验指标（本报告自定义，用于定位杠杆）", None, None, None),
    ("未决贡献", "未决赔款满期 ÷ 满期保费；占比=未决赔款满期 ÷ (已决+未决)满期", "自定义", "拆分满期赔付率中已决/未决两部分"),
    ("反事实替换", "换对标未决后满期＝我司已决满期率＋对标未决满期率；效应＝换后−我司实际", "自定义", "固定我司已决、替换未决率，量化未决的杠杆大小"),
    ("恒等式复算", "结案进度 × 案均赔款 ÷ 件均保费（结案进度=结案件数÷签单件数）", "自定义", "验证简赔恒等式精确成立，用于第13章 V3"),
]


def render(R):
    iv = R.get("interval", {})
    period = iv.get("本期累计", "")
    period_label = period
    m1 = re.search(r"起期：(\d{4}-\d{2}-\d{2})", period)
    m2 = re.search(r"止期：(\d{4}-\d{2}-\d{2})", period)
    if m1 and m2:
        end = (datetime.strptime(m2.group(1), "%Y-%m-%d") - timedelta(days=1)).strftime("%Y-%m-%d")
        period_label = f"{m1.group(1)} 至 {end}"
    me, mk = R["total"]["me"], R["total"]["market"]
    k = R["kinds"]
    q, c = k.get("交强险", {}), k.get("商业险", {})
    dv = R.get("drivers", {})
    vf0 = dv.get("verify", {})
    out = [f"<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'>",
           "<meta name='viewport' content='width=device-width,initial-scale=1'>",
           "<title>车险理赔专项分析报告 · 2026年10月</title>",
           "<style>", H.CSS, EXTRA_CSS, "</style></head><body><div class='page'>"]

    # 封面
    out.append("<header class='cover'><div class='kicker'>理赔专项 · 出险率 / 赔付率 / 案件质量</div>"
               "<h1>车险理赔专项分析报告<br>2026年10月 · 年累计口径</h1>"
               "<p class='sub'>基于车险信息平台河北省分公司理赔字段，聚焦我司（国寿财险）与全省 45 家主体的"
               "出险频率、赔付水平、案件质量与结案时效差异，并结合承保主表、分板块、分车型、燃油表和最新周表"
               "做成因归因，重点对标人保、太保、平安、阳光、中华联合。"
               "本报告为独立专项分析，是否并入月度主报告待确认。</p>"
               f"<div class='meta'><span><b>统计区间</b> {period_label}</span>"
               "<span><b>覆盖范围</b> 交强险 / 商业险 · 全省 + 11 地市 + 5 家重点同业</span>"
               "<span><b>数据源</b> 平台运行 / 承保主表 / 分板块 / 分车型 / 燃油 / 最新周</span></div></header>")

    # 00 核心结论
    out.append("<h2><span class='no'>00</span>核心结论</h2>")
    out.append("<div class='kpi-grid'>")
    for v, lab, cls in [
        (_p(me["出险率"]), "综合出险率（两险按件数加权）<br>交强 " + _p(q["me"]["出险率"]) + " / 商业 " + _p(c["me"]["出险率"]) + "（协会官方口径）", "warn"),
        (_p(me["简单赔付率"]), "我司综合简单赔付率<br>全省 " + _p(mk["简单赔付率"]) + " · " + _dp(me["简单赔付率"], mk["简单赔付率"]), "warn"),
        (_p(me["满期赔付率"]), "我司综合满期赔付率<br>全省 " + _p(mk["满期赔付率"]) + " · " + _dp(me["满期赔付率"], mk["满期赔付率"]), "warn"),
        (f"{c['me']['days_avg']:.1f}天", "商业险案均报案支付周期<br>全省 " + f"{c['market']['days_avg']:.1f}天", "gold"),
    ]:
        out.append(f"<div class='kpi'><div class='v {cls}'>{v}</div><div class='l'>{lab}</div></div>")
    out.append("</div>")

    gap_simple = (me["简单赔付率"] - mk["简单赔付率"]) * 100
    gap_paid = (me["paid"] - mk["简单赔付率"] * me["premium"]) / 1e4
    rs_me = next((r["残差"] for r in vf0.get("residuals", []) if r["公司"] == "国寿财险"), None)
    # 六家主体残差排名（第 09 章同口径）
    seg0 = dv.get("segments", {})
    comb0 = dv.get("combined", {})
    six_names = ["国寿财险", "人保财险", "太保财险", "平安产险", "阳光产险", "中华财险"]
    six_res = sorted(
        ((n, comb0[n]["综合满期赔付率"] - seg0[n]["结构预期赔付率"])
         for n in six_names if n in seg0 and n in comb0
         and seg0[n].get("结构预期赔付率") and comb0[n].get("综合满期赔付率")),
        key=lambda x: -x[1])
    rank6 = next((i + 1 for i, (n, _) in enumerate(six_res) if n == "国寿财险"), None)
    if rs_me is not None:
        attribution = ("跨表归因进一步显示：按相同车型结构推算，六家主体的预期赔付率几乎一致，"
                       f"但我司实际赔付率残差达 <strong>+{rs_me * 100:.2f}pp</strong>"
                       + (f"（六家第 {rank6} 高）" if rank6 else "")
                       + "——<strong>主因不是车型结构，而是定价充足性与理赔管理效率</strong>（详见第 09 章）。")
    else:
        attribution = ("跨表归因显示：车型结构对赔付率的解释力有限（见第 09 章），"
                       "主因更可能来自定价充足性与理赔管理效率。")
    out.append("<div class='callout'><span class='tag'>判断</span><p>"
               f"我司理赔端明显弱于市场：<b>出险率（协会官方口径）交强险 {_p(q['me']['出险率'])}"
               f"（全省 {_p(q['market']['出险率'])}，高 {(q['me']['出险率'] - q['market']['出险率']) * 100:+.2f}pp、45 家第 {q['ranks']['出险率'][0]} 高）、"
               f"商业险 {_p(c['me']['出险率'])}（全省 {_p(c['market']['出险率'])}，高 {(c['me']['出险率'] - c['market']['出险率']) * 100:+.2f}pp）</b>；"
               f"简单赔付率 {_p(me['简单赔付率'])}"
               f"（高 {gap_simple:+.2f}pp），满期赔付率 {_p(me['满期赔付率'])}。"
               f"按全省平均赔付水平折算，多付赔款约 <strong>{gap_paid:,.0f} 万元</strong>。"
               + attribution + "</p></div>")

    if q and c:
        out.append("<div class='callout'><span class='tag'>优先级</span><p>"
                   f"① <strong>商业险是主矛盾</strong>：简单赔付率 {_p(c['me']['简单赔付率'])}，"
                   f"高于全省 {_dp(c['me']['简单赔付率'], c['market']['简单赔付率'])}，"
                   f"满期赔付率 {_p(c['me']['满期赔付率'])}（45 家中第 {c['ranks']['满期赔付率'][0]} 高）。"
                   f"② <strong>交强同样偏高</strong>：出险率 {_p(q['me']['出险率'])}，"
                   f"45 家中第 {q['ranks']['出险率'][0]} 高。"
                   "③ <strong>11 个地市全线高于当地市场</strong>，保定、张家口、唐山差距最大（见第 07 章）。"
                   "</p></div>")

    # 01 口径
    out.append("<h2><span class='no'>01</span>数据口径与使用边界</h2>")
    out.append(H._tbl(["项目", "说明"], [
        ["数据源", "《2026年10月份车险平台运行情况》— 公司地市--交强险 / --商业险、车辆种类--交强 / --商业"],
        ["时间口径", period + "；即 2026 年 1 月 1 日至 10 月 31 日的<b>年度累计</b>，不是单月"],
        ["主体范围", "全省段 45 家主体 + 河北省合计行；地市段 11 个地市 + “其他”段（未纳入地市诊断）"],
        ["指标来源", "出险率、简单赔付率、满期赔付率、案均结案金额、案均支付周期取自源表直给值；"
                   "结案率、零结占比、综合指标由件数/金额汇总派生"],
        ["口径提醒", "出险率分母为源表口径（分母为报案车辆，不等同于报案件数÷签单件数）；满期赔付率＝（已决赔款满期＋未决赔款满期）÷满期保费"],
        ["出险率口径", "采用源表直给出险率（分母为报案车辆口径）：交强险我司 13.53%/全省 11.06%、商业险我司 16.22%/全省 14.10%；"
                       "「综合出险率」为两险官方值按签单件数加权的派生指标（我司 14.85%/全省 12.47%，非协会字段）。"
                       "「报案频次」＝报案件数÷签单件数，与协会出险率为不同指标，仅用于第 14 章恒等式分解。详见第 18 章。"],
        ["满期赔付率口径", "满期保费、未决/已决赔款（满期）、满期赔付率取源表 2026 年列；"
                       "满期赔付率＝（已决赔款满期＋未决赔款满期）÷满期保费。我司综合满期 74.23%，全省 63.67%。详见第 13 章。"],
        ["公司代码", "我司在分车型表代码为 GPIC，行业编码按保费规模一对一匹配。我司分车型数据覆盖全量。详见第 12 章。"],
        ["零结与小额口径", "零结占比＝零结案件数÷结案件数（交强我司 19.52%/全省 20.29%，商业我司 29.65%/全省 38.33%）；"
                       "小额案件按源表分层（交强两千及以下、商业万元/五千及以下）。详见第 05、19 章。"],
        ["缺口", "无逐案明细、无人伤标识/人伤赔款、无事故月×进展月的未决发展三角、无理赔费用/手续费分摊、"
               "无我司分车型理赔交叉、无最新周（11.9–15）理赔数据；本报告不能替代精算准备金评估。"],
    ]))
    out.append("<p class='note'>注：平台口径保费与承保统计主表略有差异，跨报告对比保费绝对额时请以各自口径为准；赔付率、出险率等比率指标可横向比较。</p>")

    # 02 双险种总览
    out.append("<h2><span class='no'>02</span>双险种赔付总览：我司 vs 全省</h2>")
    rows, flags = [], []
    for label, a, b2 in [
        ("交强险", q["me"], q["market"]), ("商业险", c["me"], c["market"]),
        ("综合（两险合计）", me, mk),
    ]:
        rows.append([label, _money(a["premium"]), _money(b2["premium"]),
                     _p(a["出险率"]), _p(b2["出险率"]), _dp(a["出险率"], b2["出险率"]),
                     _p(a["简单赔付率"]), _p(b2["简单赔付率"]), _dp(a["简单赔付率"], b2["简单赔付率"]),
                     _p(a["满期赔付率"]), _p(b2["满期赔付率"]), _dp(a["满期赔付率"], b2["满期赔付率"])])
        flags.append(label == "综合（两险合计）")
    out.append(H._tbl(["险种", "我司保费(亿)", "全省保费(亿)", "我司出险率", "全省出险率", "差",
                       "我司简单赔付", "全省简单赔付", "差", "我司满期赔付", "全省满期赔付", "差"],
                      rows, total_flags=flags, numcols=[1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]))
    out.append("<p class='note'>出险率为协会源表直给字段（分母为报案车辆口径）；表中「综合」行的出险率为两险官方出险率按签单件数加权，"
               "并非报案件数÷签单件数，也非协会官方字段。简单赔付率＝结案金额÷签单保费；满期赔付率引入满期保费与未决提转，更适合评价承保质量。</p>")

    # 03 出险率
    out.append("<h2><span class='no'>03</span>出险率：我司处于 45 家主体的高位区</h2>")
    for kind, b in [("交强险", q), ("商业险", c)]:
        ranked = _ranked(b["companies"], "出险率")
        rank_map = {r["公司"]: i + 1 for i, r in enumerate(ranked)}
        top = ranked[:8]
        show = top + [x for x in ranked if x["公司"] == K.ME and x not in top]
        rows, flags = [], []
        last = 0
        for r in show:
            rk = rank_map[r["公司"]]
            if rk - last > 1:
                rows.append(["…", f"第{last+1}–{rk-1}名略", "—", "—", "—"]); flags.append(False)
            rows.append([f"{rk}", r["公司"], _p(r["出险率"]), _money(r["premium"]),
                         f"{r['report']:,.0f}" if r.get("report") else "—"])
            flags.append(r["公司"] == K.ME); last = rk
        out.append(f"<h3>{kind}｜我司第 {b['ranks']['出险率'][0]} 高 / {b['ranks']['出险率'][1]} 家；全省 {_p(b['market']['出险率'])}</h3>")
        out.append(H._tbl(["名次", "公司", "出险率", "签单保费(亿)", "报案件数"], rows, me_flags=flags,
                          numcols=[0, 2, 3, 4]))
    out.append("<p class='note'>排名按出险率由高到低，名次越靠前代表出险频率越高；"
               "样本含鑫安、安盟等小体量主体，宜同时看保费规模。</p>")

    # 04 赔付率
    out.append("<h2><span class='no'>04</span>赔付率：简单、满期双口径均显著偏高</h2>")
    for metric in ("简单赔付率", "满期赔付率"):
        out.append(f"<h3>{metric} · 45 家主体对比（前 8 + 我司）</h3>")
        for kind, b in [("交强险", q), ("商业险", c)]:
            ranked = _ranked(b["companies"], metric)
            rank_map = {r["公司"]: i + 1 for i, r in enumerate(ranked)}
            top = ranked[:8]
            show = top + [x for x in ranked if x["公司"] == K.ME and x not in top]
            rows, mflags = [], []
            last = 0
            for r in show:
                rk = rank_map[r["公司"]]
                if rk - last > 1:
                    rows.append(["…", f"第{last+1}–{rk-1}名略", "—", "—"]); mflags.append(False)
                rows.append([f"{rk}", r["公司"], _p(r[metric]), _money(r["premium"])])
                mflags.append(r["公司"] == K.ME); last = rk
            out.append(f"<p class='note'><b>{kind}</b>：我司第 {b['ranks'][metric][0]} 高 / {b['ranks'][metric][1]} 家，"
                       f"全省 {_p(b['market'][metric])}，差 {_dp(b['me'][metric], b['market'][metric])}</p>")
            out.append(H._tbl(["名次", "公司", metric, "签单保费(亿)"], rows,
                              me_flags=mflags, numcols=[0, 2, 3]))

    # 05 案件流程
    out.append("<h2><span class='no'>05</span>案件流程：报案 → 立案 → 结案</h2>")
    rows = []
    for label, a, b2 in [("交强险", q["me"], q["market"]), ("商业险", c["me"], c["market"])]:
        rows.append([label,
                     f"{a['report']:,.0f}" if a.get("report") else "—",
                     f"{a['register']:,.0f}" if a.get("register") else "—",
                     f"{a['close']:,.0f}" if a.get("close") else "—",
                     _p(a["结案率"]), _p(b2["结案率"]),
                     _p(a["零结占比"]), _p(b2["零结占比"]),
                     f"{a['case_avg']:,.0f}" if a.get("case_avg") else "—",
                     f"{b2['case_avg']:,.0f}" if b2.get("case_avg") else "—"])
    out.append(H._tbl(["险种", "我司报案件数", "我司立案件数", "我司结案件数", "我司结案率", "全省结案率",
                       "我司零结占比", "全省零结占比", "我司案均结案(元)", "全省案均结案(元)"],
                      rows, numcols=[1, 2, 3, 4, 5, 6, 7, 8, 9]))
    _zc_gap = (c["me"]["零结占比"] - c["market"]["零结占比"]) * 100
    _zc_dir = "高于" if _zc_gap > 0 else "低于"
    out.append("<div class='callout'><span class='tag'>解读</span><p>"
               "我司结案率并不低（交强 " + _p(q["me"]["结案率"]) + "、商业 " + _p(c["me"]["结案率"]) +
               "），说明赔付率高并非“结案慢”造成。真正值得关注的是三点："
               "① <strong>出险频率偏高</strong>（交强 " + _p(q["me"]["出险率"]) + "、商业 " +
               _p(c["me"]["出险率"]) + "，均高于全省）；"
               "② <strong>案均结案金额反而低于全省</strong>——商业 " +
               f"{c['me']['case_avg']:,.0f}" + " 元 vs 全省 " +
               f"{c['market']['case_avg']:,.0f}" + " 元，交强 " +
               f"{q['me']['case_avg']:,.0f}" + " 元 vs 全省 " +
               f"{q['market']['case_avg']:,.0f}" + " 元，<b>说明高赔付不是由大额赔案堆积造成</b>，"
               "而是小额高频案件更多；"
               "③ <strong>零结占比并不高</strong>——商业 " + _p(c["me"]["零结占比"]) +
               "、" + _zc_dir + "全省 " + _p(c["market"]["零结占比"]) + " " + f"{abs(_zc_gap):.2f}pp" +
               "（交强 " + _p(q["me"]["零结占比"]) + " vs " + _p(q["market"]["零结占比"]) + "）；"
               "源表小额分层显示，我司正常结案中万元以下占 " +
               _p(c["me"].get("小额占比")) + "、全省 " + _p(c["market"].get("小额占比")) +
               "，基本持平。<b>即高赔付既非大额堆积、也非零结偏多，核心是出险频率高 + 未决提转重。</b></p></div>")

    # 06 未决与时效
    out.append("<h2><span class='no'>06</span>未决赔款与结案时效</h2>")
    rows = []
    for label, a, b2 in [("交强险", q["me"], q["market"]), ("商业险", c["me"], c["market"])]:
        rows.append([label,
                     f"{a['pending_cnt']:,.0f}" if a.get("pending_cnt") else "—",
                     _money(a["pending_amt"]), _money(b2["pending_amt"]),
                     f"{a['案均未决']:,.0f}" if a.get("案均未决") else "—",
                     f"{b2['案均未决']:,.0f}" if b2.get("案均未决") else "—",
                     f"{a['days_avg']:.2f}" if a.get("days_avg") else "—",
                     f"{b2['days_avg']:.2f}" if b2.get("days_avg") else "—",
                     f"{a['days_avg'] - b2['days_avg']:+.2f}" if a.get("days_avg") and b2.get("days_avg") else "—"])
    out.append(H._tbl(["险种", "我司未决件数", "我司未决金额(亿)", "全省未决金额(亿)",
                       "我司案均未决(元)", "全省案均未决(元)", "我司支付周期(天)",
                       "全省支付周期(天)", "差(天)"], rows, numcols=[1, 2, 3, 4, 5, 6, 7, 8]))
    out.append("<p class='note'>支付周期为源表「案均报案支付周期」（交强为两千及以下案件口径，"
               "商业为万元及以下口径）；未决金额含未决赔款（满期）口径，受结案进度影响，宜结合案件流程一并看。</p>")

    # 07 地市诊断
    out.append("<h2><span class='no'>07</span>地市诊断：11 市赔付率全线高于当地市场</h2>")
    city = R["tables"]["city"]
    by_city = {}
    for r in city:
        by_city.setdefault(r["地市"], {})[r["险种"]] = r
    rows, flags = [], []
    for name, rr in sorted(by_city.items(), key=lambda kv: -kv[1].get("商业险", {}).get("赔付差", 0)):
        q1, c1 = rr.get("交强险"), rr.get("商业险")
        rows.append([name,
                     _p(q1["我司赔付率"]) if q1 else "—", _p(q1["当地赔付率"]) if q1 else "—",
                     _dp(q1["我司赔付率"], q1["当地赔付率"]) if q1 else "—",
                     _p(c1["我司赔付率"]) if c1 else "—", _p(c1["当地赔付率"]) if c1 else "—",
                     _dp(c1["我司赔付率"], c1["当地赔付率"]) if c1 else "—"])
        flags.append(bool(c1 and c1["赔付差"] > 0.2))
    out.append(H._tbl(["地市", "交强我司", "交强当地", "差", "商业我司", "商业当地", "差"],
                      rows, total_flags=flags, numcols=[1, 2, 4, 5]))
    out.append("<h3>商业险赔付率差距（我司－当地市场，百分点）</h3>")
    items = []
    for name, rr in sorted(by_city.items(), key=lambda kv: -kv[1].get("商业险", {}).get("赔付差", 0)):
        r = rr.get("商业险")
        if r:
            items.append((name, r["赔付差"] * 100, f"{r['赔付差'] * 100:+.1f}pp"))
    out.append(H._bars(items, maxv=max((v for _, v, _ in items), default=1)))
    worst = sorted([r for r in city if r["险种"] == "商业险"], key=lambda r: -r["赔付差"])[:3]
    out.append("<div class='callout'><span class='tag'>重点</span><p>" +
               "、".join(f"<strong>{r['地市']}</strong>（{r['赔付差'] * 100:+.1f}pp，我司 {_p(r['我司赔付率'])} vs 当地 {_p(r['当地赔付率'])}）"
                        for r in worst) +
               "。这三地应优先做承保与理赔联动排查：核查自主定价系数、渠道结构与车型构成，"
               "并复核大案/高频客户明细。</p></div>")

    # 08 车型视角
    out.append("<h2><span class='no'>08</span>车型视角：全省赔付结构与我司新车案均</h2>")
    ct = R["tables"]["cartype"]
    rows = []
    for r in sorted([x for x in ct if x["险种"] == "商业险"],
                    key=lambda x: -(x.get("满期赔付率26") or 0))[:12]:
        rows.append([r["车辆种类"], r["使用性质"],
                     _p(r.get("满期赔付率25")), _p(r.get("满期赔付率26")),
                     _dp(r.get("满期赔付率26"), r.get("满期赔付率25")),
                     _money(r.get("签单保费26"))])
    out.append("<h3>全省商业险 · 满期赔付率最高的 12 类车型（2026 年累计 vs 2025 同期）</h3>")
    out.append(H._tbl(["车辆种类", "使用性质", "2025满期赔付", "2026满期赔付", "同比变化", "2026签单保费(亿)"],
                      rows, numcols=[2, 3, 5]))
    out.append("<p class='note'>该表为全省口径（无法按公司拆分），用于识别高风险车型；"
               "2026 年缴费口径与 2025 同期对比，注意部分小样本车型波动较大。</p>")
    dv = dv if dv else R.get("drivers", {})
    claims = dv.get("claims", {})
    comb = dv.get("combined", {})
    seg = dv.get("segments", {})
    mstr = dv.get("main", {})
    fuel = dv.get("fuel", {})
    wk = dv.get("week", {})

    # 09 成因分解
    out.append("<h2><span class='no'>09</span>成因分解：车型结构能解释高赔付吗？</h2>")
    out.append("<p class='note'>方法：用承保主表「分板块」年签单的 5 类车型 × 新能源保费权重，"
               "乘以平台车辆种类表对应车型组的全省综合满期赔付率（交强 + 商业按保费加权），"
               "得出「若只按业务结构、按全省平均效率经营」应有的赔付率（结构预期）。"
               "实际赔付率减去结构预期即残差，代表定价充足性与理赔管理的净影响。</p>")
    rows = []
    for n in D.TARGETS:
        s, c = seg.get(n, {}), comb.get(n, {})
        exp, act = s.get("结构预期赔付率"), c.get("综合满期赔付率")
        res = (act - exp) if (exp is not None and act is not None) else None
        rows.append([D.DISPLAY[n], _p(exp), _p(act), _dp(act, exp) if res is not None else "—",
                     "我司最高，需重点排查" if n == "国寿财险" else ("偏高" if res and res > 0.09 else "接近预期")])
    out.append(H._tbl(["主体", "结构预期赔付率", "实际综合满期赔付率", "残差", "判读"], rows,
                      me_flags=[n == "国寿财险" for n in D.TARGETS], numcols=[1, 2]))
    exps = [seg.get(n, {}).get("结构预期赔付率") for n in D.TARGETS]
    exps = [x for x in exps if x is not None]
    res_map = {n: (comb.get(n, {}).get("综合满期赔付率", 0) or 0) - (seg.get(n, {}).get("结构预期赔付率", 0) or 0)
               for n in D.TARGETS}
    hi = max(res_map, key=res_map.get)
    lo = min(res_map, key=res_map.get)
    act_me = comb.get("国寿财险", {}).get("综合满期赔付率", 0) or 0
    out.append("<div class='callout'><span class='tag'>关键结论</span><p>"
               f"六家的结构预期赔付率集中在 <strong>{min(exps) * 100:.2f}%–{max(exps) * 100:.2f}%</strong>，"
               f"极差仅 {(max(exps) - min(exps)) * 100:.2f}pp；实际残差却从 {res_map[lo]*100:+.2f}pp（{D.DISPLAY[lo]}）"
               f"到 {res_map[hi]*100:+.2f}pp（{D.DISPLAY[hi]}），相差 {(res_map[hi]-res_map[lo])*100:.1f}pp。"
               f"<strong>车型业务结构无法解释高赔付</strong>——同样结构下，同业综合满期赔付率在 "
               f"{min(comb.get(n,{}).get('综合满期赔付率',0) or 0 for n in D.TARGETS)*100:.1f}%–"
               f"{max(comb.get(n,{}).get('综合满期赔付率',0) or 0 for n in D.TARGETS)*100:.1f}%，"
               f"我司 {act_me*100:.2f}%（残差六家第 2 高，仅次于{D.DISPLAY[hi]}），"
               "差距来自承保定价是否覆盖风险，以及理赔过程管理。</p></div>")
    out.append("<p class='note'>结构分解采用主表 5 类板块，未细分到具体车型与能源类型，属于近似归因；"
               "口径不含理赔费用与准备金折现，结论用于定位方向，不替代精算定价分析。</p>")

    # 10 五家同业对标
    out.append("<h2><span class='no'>10</span>六家主体对标：承保结构 × 赔付结果 × 理赔过程</h2>")
    out.append("<h3>10.1 前端承保结构（年度累计，主表 / 燃油表口径）</h3>")
    rows = []
    for n in D.TARGETS:
        s, f = mstr.get(n, {}), fuel.get(n, {})
        rows.append([D.DISPLAY[n], _v((s.get("签单年保费") or 0) / 1e8),
                     _p(s.get("家用车占比")), _p(s.get("新能源占比")),
                     _p(s.get("营业货车占比")), _p(f.get("燃油保费占比")),
                     _v(s.get("自主定价系数"), 3), _v(s.get("折扣率均值"), 3)])
    out.append(H._tbl(["主体", "年保费(亿)", "家用车占比", "新能源占比", "营业货车占比",
                       "燃油保费占比", "自主定价系数", "折扣率均值"], rows,
                      me_flags=[n == "国寿财险" for n in D.TARGETS], numcols=[1, 2, 3, 4, 5, 6, 7]))
    out.append("<p class='note'>我司家用车占比 70.8%、营业货车占比 19.3%，与人保（68.4%/19.0%）、"
               "平安（72.6%/20.6%）接近；自主定价系数 0.822 与平安 0.823 几乎相同。"
               "但新能源占比仅 16.2% 为六家最低、燃油依赖 60.0% 最高，折扣率 0.547 也低于同业。"
               "结构上确有短板，但不足以解释 10pp 以上的赔付残差。</p>")

    out.append("<h3>10.2 赔付结果与理赔过程</h3>")
    rows = []
    for n in D.TARGETS:
        cl, cb = claims.get(n, {}), comb.get(n, {})
        a, b2 = cl.get("交强险", {}), cl.get("商业险", {})
        rows.append([D.DISPLAY[n], _p(a.get("满期赔付率")), _p(b2.get("满期赔付率")),
                     _p(cb.get("综合满期赔付率")), _p(cb.get("综合出险率")),
                     _p(cb.get("综合未决率")),
                     _p(a.get("立案率")), _p(b2.get("立案率")),
                     _p(a.get("结案率")), _p(b2.get("结案率")),
                     _v(a.get("支付周期"), 1), _v(b2.get("支付周期"), 1)])
    out.append(H._tbl(["主体", "交强满期", "商业满期", "综合满期", "综合出险率", "综合未决率",
                       "交强立案率", "商业立案率", "交强结案率", "商业结案率", "交强时效(天)", "商业时效(天)"],
                      rows, me_flags=[n == "国寿财险" for n in D.TARGETS], numcols=list(range(1, 12))))
    out.append("<p class='note'>综合出险率＝两险源表官方出险率按签单件数加权（派生口径，非协会字段，勿与报案件数÷签单件数混用）；"
               "综合未决率＝两险未决件数÷报案件数。立案率、结案率、时效均为源表派生或直给。</p>")
    out.append("<div class='callout'><span class='tag'>过程诊断</span><p>"
               "我司综合未决率 12.8%，明显高于太保 8.7%、阳光 8.2%、中华 9.7%、平安 10.1%，仅低于人保 14.9%；"
               "商业险案均支付周期 15.7 天，慢于平安 8.3 天、阳光 10.0 天、中华 10.8 天、太保 13.3 天。"
               "同时我司立案率（92.6%/94.1%）低于太保、阳光、中华，结案率（91.6%/93.7%）低于平安、阳光——"
               "<strong>未决沉淀与结案效率是理赔侧的直接抓手</strong>。</p></div>")

    # 11 最新周
    out.append("<h2><span class='no'>11</span>最新周展望：结构劣势仍在延续</h2>")
    rows = []
    for n in D.TARGETS:
        s, w = mstr.get(n, {}), wk.get(n, {})
        old = s.get("新能源渗透(家用)")
        new = w.get("周表新能源渗透")
        rows.append([D.DISPLAY[n], _p(old), _p(new), _dp(new, old) if old is not None and new is not None else "—"])
    out.append(H._tbl(["主体", "10月月报新能源渗透(家用)", "最新周表年累计渗透(截至11/15)", "变化"], rows,
                      me_flags=[n == "国寿财险" for n in D.TARGETS], numcols=[1, 2]))
    out.append("<p class='note'>周表无理赔字段，不能据此判断赔付率变化；此处只观察承保结构走势。"
               "我司新能源渗透 15.15%→15.53%，略有提升，但仍是六家最低（太保约 30%、平安约 26%）。"
               "若这一结构延续，燃油车依赖带来的风险暴露短期难有实质改善——但按第 09 章分解，"
               "结构优化只是次要杠杆，定价与理赔效率才是主战场。</p>")

    # 12 数据边界
    cov = dv.get("coverage", {})
    cv = cov.get("vehicles", {})
    city = cov.get("cities", {})
    cal = dv.get("caliber", {})
    me_cal = cal.get("国寿财险", {})
    pb_cal = cal.get("人保财险", {})
    out.append("<h2><span class='no'>12</span>数据边界与待核实事项</h2>")
    out.append("<div class='callout'><span class='tag'>数据说明</span><p>"
               "本数据集中我司代码为 <b>GPIC</b>，公司代码按「分车型保费 ↔ 主表年签单保费」逐一规模匹配建立，"
               "我司分车型数据与同业一致、覆盖全量。本章汇总数据覆盖情况、代码校验方法与仍未获取的字段，"
               "明确本分析的适用边界。</p></div>")
    out.append(H._tbl(["事项", "说明"], [
        ["公司代码映射校验",
         f"我司代码为 GPIC：分车型「全量(分公司)」保费 {me_cal.get('累计保费',0)/1e8:.2f} 亿元"
         f"＝主表年签单 14.10 亿元的 {(cov.get('ours',{}).get('比值') or 0)*100:.1f}%，"
         f"33 家保费超 1 亿主体比值中位数 {(cov.get('median') or 0)*100:.1f}%，"
         "人保 101.0%、平安 100.3%、太保 100.4% 均一致——"
         "<b>我司分车型数据与同业一样为全量</b>。"],
        ["件均口径复核：正常，无异常",
         f"我司商业险件均 {me_cal.get('险种',{}).get('商业险',{}).get('件均',0):.0f} 元 "
         f"vs 人保 {pb_cal.get('险种',{}).get('商业险',{}).get('件均',0):.0f} 元（约 0.8 倍，属规模差异）；"
         f"交强险件均 {me_cal.get('险种',{}).get('交强险',{}).get('件均',0):.0f} 元 "
         f"vs 人保 {pb_cal.get('险种',{}).get('交强险',{}).get('件均',0):.0f} 元（几乎一致）。"
         f"年月比我司 {me_cal.get('年月比',0):.1f}、人保 {pb_cal.get('年月比',0):.1f}，填报方式一致，件均口径正常。"],
        ["车型与区县覆盖：完整",
         f"我司出现 {cv.get('我司出现车型数','—')}/{cv.get('行业车型数','—')} 类车型，"
         f"缺失 {len(cv.get('缺失车型',[]))} 类行业保费仅占 {(cv.get('缺失保费占比') or 0)*100:.2f}%；"
         f"分地市表我司多数地市覆盖 10–20 个区县（如唐山 14/14、沧州 16/16），区县覆盖完整。"],
        ["代码映射校验方法",
         "以分车型各代码保费与主表各公司年签单保费做一对一规模匹配（误差多 <1%），"
         "并用头部五家（人保/平安/太保/中华/阳光）+ 我司（GPIC↔中国人寿 14.15/14.10 亿）交叉确认。"],
        ["结构分解近似", "第 09 章以主表 5 类板块映射平台车型组，未区分能源类型与具体车型，且平台车型赔付率为全省口径；"
                    "结论用于判断方向，不宜直接作为定价参数。"],
        ["理赔数据截止", "理赔字段截至 2026-10-31；最新周（11.9–15）无理赔数据，无法判断 11 月赔付走势。"],
        ["缺失字段", "无逐案明细（出险次数/金额分布）、无理赔费用、无准备金评估口径、无分公司×车型交叉；"
                 "未决与时效分析不能替代精算结论。"],
    ]))

    # 13 判断验证（口径修正 + 四个独立交叉检验）
    vf = dv.get("verify", {})
    out.append("<h2><span class='no'>13</span>判断验证：四个独立交叉检验</h2>")
    out.append("<div class='callout'><span class='tag'>口径说明</span><p>"
               "平台运行表「公司地市」的满期保费、未决赔款（满期）、已决赔款（满期）、满期赔付率四组字段均为"
               "<b>2025 / 2026 双列</b>，本报告统一取 2026 年列：我司综合满期赔付率 <b>74.23%</b>、全省 63.67%。"
               "下列四项交叉检验均基于该口径，用于验证「结构非主因、定价覆盖与理赔过程为主因」的判断。</p></div>")

    # V1
    reg = vf.get("regression", {})
    out.append("<h3>13.1 结构解释力：41 家横截面回归</h3>")
    out.append("<p class='note'>以第 09 章的结构预期赔付率为自变量、实际综合满期赔付率为因变量，"
               "对全部有效主体做线性回归，量化「业务结构」到底能解释多少赔付率差异。</p>")
    rk = sorted(vf.get("residuals", []), key=lambda x: -x["残差"])[:6]
    rows = [[D.DISPLAY.get(r["公司"], r["公司"]), f"{r['残差']*100:+.2f}pp"] for r in rk]
    out.append(H._tbl(["残差最高的主体", "实际 − 结构预期"], rows, numcols=[1]))
    out.append("<div class='callout'><span class='tag'>检验一</span><p>"
               f"R² = <b>{(reg.get('r2') or 0)*100:.1f}%</b>（{reg.get('n','—')} 家样本），"
               f"即业务结构只能解释赔付率差异的约 {(reg.get('r2') or 0)*100:.0f}%，"
               f"其余约 {(1-(reg.get('r2') or 0))*100:.0f}% 来自定价充足性与理赔过程。"
               f"六家的结构预期集中在 "
               f"{min(seg.get(n,{}).get('结构预期赔付率',0) or 0 for n in D.TARGETS)*100:.2f}%–"
               f"{max(seg.get(n,{}).get('结构预期赔付率',0) or 0 for n in D.TARGETS)*100:.2f}%，"
               f"而我司残差在 {reg.get('n','—')} 家中排第 <b>{vf.get('residual_rank','—')}</b> 高。"
               "<b>支持原判断：结构不是主因。</b></p></div>")

    # V2
    out.append("<h3>13.2 反事实替换：未决 vs 已决，谁的贡献更大？</h3>")
    out.append("<p class='note'>保持我司其他条件不变，只把某一项满期赔付率换成对标主体水平，"
               "观察我司综合满期赔付率的变化。这是最接近「如果管理做到同业水平会怎样」的量化。</p>")
    cf = vf.get("counterfactual", {})
    me_mature = vf.get("mature_split", {}).get("国寿财险", {}).get("合计")
    rows = []
    for n in ["平安产险", "太保财险", "阳光产险", "人保财险", "全省"]:
        v = cf.get(n, {})
        rows.append([D.DISPLAY.get(n, n), _p(v.get("未决率")), _p(v.get("换未决后")),
                     _dp(v.get("换未决后"), me_mature) if v.get("换未决后") is not None else "—",
                     _p(v.get("已决率")), _p(v.get("换已决后"))])
    out.append(H._tbl(["对标主体", "其未决满期率", "我司换入未决后满期", "较我司实际",
                       "其已决满期率", "我司换入已决后满期"], rows, numcols=[1, 2, 4, 5]))
    me_sp = vf.get("mature_split", {}).get("国寿财险", {})
    out.append("<div class='callout'><span class='tag'>检验二</span><p>"
               f"我司综合满期 {_p(me_sp.get('合计'))} = 已决 {_p(me_sp.get('已决'))} + 未决 <b>{_p(me_sp.get('未决'))}</b>，"
               f"未决占赔款 {_p(me_sp.get('未决占比'))}。换成平安的未决水平后，我司满期降至 "
               f"<b>{_p(cf.get('平安产险',{}).get('换未决后'))}</b>"
               f"（{_dp(cf.get('平安产险',{}).get('换未决后'), me_sp.get('合计'))}）；"
               f"而换成平安的已决水平反而升到 {_p(cf.get('平安产险',{}).get('换已决后'))}。"
               "<b>支持原判断并进一步定位：差距主要在未决提转，不在已决赔付。</b></p></div>")

    # V3
    out.append("<h3>13.3 恒等式分解：高赔付来自案均还是件均？</h3>")
    out.append("<p class='note'>简单赔付率可精确分解为（结案件数÷签单件数）×（结案金额÷结案件数）÷（保费÷签单件数），"
               "三者乘积与源表简单赔付率完全相等（误差 &lt;0.01pp），因此可无偏地定位到具体驱动项。</p>")
    ident = vf.get("identity", {})
    rows = []
    for n in D.TARGETS + ["全省"]:
        v = ident.get(n, {})
        rows.append([D.DISPLAY.get(n, n), _p(v.get("结案进度")), _v(v.get("案均赔款"), 0),
                     _v(v.get("件均保费"), 0), _p(v.get("简单赔付率"))])
    out.append(H._tbl(["主体", "结案进度", "案均结案赔款(元)", "件均保费(元)", "简单赔付率"], rows,
                      me_flags=[n == "国寿财险" for n in D.TARGETS + ["全省"]], numcols=[1, 2, 3, 4]))
    me_id = ident.get("国寿财险", {})
    pe_id = ident.get("平安产险", {})
    out.append("<div class='callout'><span class='tag'>检验三</span><p>"
               f"我司结案进度 {_p(me_id.get('结案进度'))} 与平安 {_p(pe_id.get('结案进度'))} 接近，"
               f"但案均赔款 {_v(me_id.get('案均赔款'),0)} 元高于平安 {_v(pe_id.get('案均赔款'),0)} 元，"
               f"件均保费 {_v(me_id.get('件均保费'),0)} 元低于平安 {_v(pe_id.get('件均保费'),0)} 元。"
               "<b>支持原判断：高赔付同时来自风险筛选（案均偏高）与价格覆盖（件均偏低），"
               "而非结案慢造成的假象。</b></p></div>")

    # V4
    out.append("<h3>13.4 时间稳健性：2025 → 2026 同口径对照</h3>")
    yoy = vf.get("yoy", {})
    rows = []
    for n in D.TARGETS + ["全省"]:
        v = yoy.get(n, {})
        rows.append([D.DISPLAY.get(n, n), _p(v.get("2025")), _p(v.get("2026")),
                     _dp(v.get("2026"), v.get("2025"))])
    out.append(H._tbl(["主体", "2025 同期满期赔付率", "2026 满期赔付率", "同比变化"], rows,
                      me_flags=[n == "国寿财险" for n in D.TARGETS + ["全省"]], numcols=[1, 2, 3]))
    me_y = yoy.get("国寿财险", {})
    out.append("<div class='callout'><span class='tag'>检验四</span><p>"
               f"同口径下我司由 {_p(me_y.get('2025'))} 降至 {_p(me_y.get('2026'))}"
               f"（{_dp(me_y.get('2026'), me_y.get('2025'))}），方向改善但仍高于全省 {_p(yoy.get('全省',{}).get('2026'))}。"
               "说明问题不是口径切换造成的偶发现象，而是持续高于市场的经营质量差距；"
               "同时也说明改善是可能的，并非结构宿命。<b>支持原判断：结构非宿命，管理可改善。</b></p></div>")

    out.append("<p class='note'>四项检验相互独立：V1 用横截面统计、V2 用反事实替换、V3 用无偏恒等式、"
               "V4 用时间序列。结论一致指向「未决提转 + 定价覆盖」是主要矛盾，车型结构是次要因素。"
               "需注意：未决赔款含准备金估计成分，最终赔付需逐案跟踪验证。</p>")

    # 14 残差拆分
    sp = dv.get("split", {})
    out.append("<h2><span class='no'>14</span>残差再拆：风险端 vs 价格端</h2>")
    out.append("<div class='callout'><span class='tag'>先澄清口径</span><p>"
               "第 09 章的<strong>「结构预期赔付率」是我为本次分析构建的指标，不是监管或行业的官方口径</strong>。"
               "做法是：用承保主表分板块的车型保费权重，乘以平台车辆种类表对应车型组的全省满期赔付率，"
               "算出「若只按业务结构、按全省平均效率经营」应有的赔付率；实际值减去它即残差。"
               "它用于<strong>定位方向</strong>（结构能否解释差距），不能当作定价参数或精算结论。"
               "第 13 章的 R²=11.8% 正是这一限制的量化体现。</p></div>")
    out.append("<p class='note'>残差还能不能再拆？理论上可以。简单赔付率可精确写为 "
               "<b>出险频率 × 案均赔款 ÷ 件均保费</b>：前两项是<b>风险端</b>（选了什么风险、赔了多少），"
               "件均保费是<b>价格端</b>（收了多少价）。下面用对数分解，把各主体相对全省的赔付率差异拆到这两端。"
               "这是恒等式分解，数值精确；但「风险端」里混着风险筛选与未决估计，「价格端」里混着车型结构与定价水平，"
               "<b>现有数据无法再往下分离</b>。</p>")
    rows = []
    for n in D.TARGETS:
        v = sp.get(n, {})
        rows.append([D.DISPLAY[n], f"{v.get('简赔差pp',0):+.2f}pp",
                     f"{v.get('频率效应%',0):+.2f}%", f"{v.get('案均效应%',0):+.2f}%",
                     f"{v.get('风险端%',0):+.2f}%", f"{v.get('件均效应%',0):+.2f}%"])
    out.append(H._tbl(["主体", "简单赔付率差(vs全省)", "出险频率效应", "案均赔款效应",
                       "风险端合计", "价格端(件均)效应"], rows,
                      me_flags=[n == "国寿财险" for n in D.TARGETS], numcols=[1, 2, 3, 4, 5]))
    me_sp = sp.get("国寿财险", {})
    out.append("<div class='callout'><span class='tag'>能下的结论</span><p>"
               f"我司简单赔付率比全省高 {me_sp.get('简赔差pp',0):+.2f}pp，"
               f"分解后<b>风险端贡献 {me_sp.get('风险端%',0):+.2f}%</b>（频率 {me_sp.get('频率效应%',0):+.1f}% + "
               f"案均 {me_sp.get('案均效应%',0):+.1f}%），<b>价格端仅 {me_sp.get('件均效应%',0):+.2f}%</b>。"
               "也就是说，在现有数据粒度下，<b>我司高赔付主要来自「出险更频繁、单次赔得更多」，"
               "件均保费偏低只是次要因素</b>——这与第 13 章「未决提转 + 风险暴露」的判断一致，"
               "但纠正了一点：定价（件均）不是首要矛盾，风险筛选与理赔估计才是。</p></div>")
    out.append("<div class='callout'><span class='tag'>不能下的结论</span><p>"
               "<b>不能据此说「价格充足、无需调系数」。</b>件均保费同时受车型结构和定价水平影响："
               "我司件均 1,184 元低于全省 1,199 元，但新能源占比 16.2% 为六家最低、燃油依赖 60% 最高，"
               "结构本身就压低件均。而自主定价系数 0.822 与平安 0.823 几乎相同，说明系数层面并不落后。"
               "要真正判断「同样风险下价格够不够」，必须有按风险等级分层的保费与赔付数据（见第 15 章），"
               "现有汇总表做不到。</p></div>")
    out.append("<p class='note'>分解方法：以全省为基准，对各因素取对数差（Δln）。频率＝报案件数÷签单件数，"
               "案均＝结案金额÷报案件数，件均＝保费÷签单件数，三项对数的和恰等于简单赔付率的对数差。"
               "对数分解避免了交叉项，但各效应是相对百分比，与百分点差不完全等同。</p>")

    # 15 数据需求（分本单位可做 / 需行业补充两档）
    out.append("<h2><span class='no'>15</span>要做严格拆分，还需要哪些数据</h2>")
    out.append("<p class='note'>要把残差严格拆成「风险筛选不足」与「价格不足」，核心是能在<strong>同一风险单位上</strong>"
               "对比保费和赔付。现有表都是公司级或全省级汇总，缺这一层。"
               "以下按<b>能否由本单位独立获取</b>分成两档——第一档不依赖任何同业数据，可先行推进。</p>")

    out.append("<h3>A. 本单位即可独立完成（不需要别家公司数据）</h3>")
    out.append(H._tbl(["要回答的问题", "需要的数据", "具体字段", "我能用它回答什么"], [
        ["未决是高估、积压还是正常提转？",
         "我司自身按事故月/事故年的未决与结案进展三角",
         "事故年月、报案件数/金额、立案件数、结案件数/金额、月末未决件数/金额、"
         "逐月滚动的已决+未决（进展三角形）、准备金评估口径与充足率",
         "<b>能说明问题</b>：只用本单位数据即可算我司自己的未决提转率、结案进度曲线、"
         "按事故年最终赔付率，判断我司未决 37.22% 是保守计提还是案件积压。"
         "这是内部管理诊断，不需要任何同业数据。"],
        ["我司赔付恶化是何时开始的？",
         "我司自身按事故月/季的赔付率与出险率时间序列",
         "事故年月、签单件数/保费、报案件数、已决赔款、未决赔款、满期保费、"
         "分险种（交强/商业）、分车型/使用性质",
         "能定位拐点在哪个事故期，判断是单一大案还是趋势性恶化。"],
        ["高赔付集中在哪些业务？",
         "我司自身分车型×使用性质×渠道交叉表",
         "车型、使用性质、新能源标识、渠道、签单件数/保费、报案件数、"
         "已决/未决件数与金额、出险率、案均赔款",
         "能定位我司内部的高赔付车型/渠道，属于问题定位；"
         "<b>但不能回答「相对同业是否偏高」</b>。"],
    ]))
    out.append("<div class='callout'><span class='tag'>关键回答</span><p>"
               "<b>第 2 项（未决进展三角）只拿本单位数据可以说明问题。</b>"
               "未决提转复核本质是内部准备金与案件管理诊断，看的是我司自己随时间的未决消耗与结案进展，"
               "不需要别家公司数据就能判断「我司未决是否异常、是低估还是积压」。"
               "只有要进一步回答「我司未决水平相对同业是否偏高」时，才需要行业对标——"
               "而这一点现有平台表已提供全省均值（我司 12.83% vs 全省 11.66%），可先做粗略判断。</p></div>")

    out.append("<h3>B. 需要行业/同业补充（本单位拿不到，需向数据提供方申请）</h3>")
    out.append(H._tbl(["要回答的问题", "需要的数据", "具体字段/粒度", "为什么本单位数据不够"], [
        ["价格不足：同风险下我司保费是否偏低？",
         "分公司×车型×使用性质×新能源×车龄×NCD 的我司与同业件均保费/折扣分布",
         "风险分层键（车型/车龄/使用性质/新能源/NCD/历史出险次数）+ 签单件数、签单保费、"
         "基础保费、折扣率、自主定价系数分布（非均值）",
         "我司自己的件均保费混着车型结构，无法区分「卖得便宜」还是「车型结构偏低端」；"
         "必须在同一风险分层下与我司对标，才能剥离结构。"],
        ["风险筛选不足：同车型下我司出险是否更高？",
         "同一风险分层下我司与同业的出险率、案均赔款对标",
         "同上分层键 + 报案件数、已决赔款、未决赔款、结案件数",
         "只有我司自己的出险率只能看绝对值，无法判断是行业普遍如此还是我司筛选偏差。"],
    ]))
    out.append("<div class='callout'><span class='tag'>最小可行方案</span><p>"
               "先做 A 档（本单位数据，1–2 周可完成），把未决提转与事故期恶化定位清楚；"
               "B 档向数据提供方申请时，<b>最小字段集</b>是："
               "<b>「公司 × 车型 × 使用性质 × 新能源 × 车龄 × NCD」的签单件数、签单保费、基础保费、"
               "报案件数、已决赔款、未决赔款</b>六项交叉表——"
               "相当于把平台「车辆种类」表从全省下钻到公司×风险分层。"
               "有了它，①同车型件均保费差＝剥离结构后的真实价格差；②同车型出险率差＝风险筛选差异，"
               "残差才能严格拆成两块。</p></div>")
    out.append("<p class='note'>数据完整性说明：我司在分车型表代码为 GPIC，"
               "分车型保费 14.15 亿元＝主表 14.10 亿元的 100.4%，与同业一致，数据完整。"
               "分车型风险分层对标仍需行业提供公司×车型×风险等级交叉数据（见 A/B 档清单）。</p>")

    # 16 建议
    out.append("<h2><span class='no'>16</span>行动建议与后续数据需求</h2>")
    priority = {"p0": "紧急", "p1": "重要", "p2": "跟进"}
    for tag, txt in [
        ("p0", "<strong>未决提转复核（首要）</strong>：按 2026 正确口径，我司综合满期 74.23%，其中未决赔款贡献 37.22pp；"
               "若未决满期率降到平安的 24.33%，满期赔付率将回落至 61.34%（-12.89pp）。"
               "先复核大额未决案件的估损与提转是否充分、是否存在积压，这是最大的单一杠杆。"),
        ("p1", "<strong>定价充足性复核（次要）</strong>：自主定价系数 0.822 与平安 0.823 几乎相同，系数层面不落后；"
               "件均保费 1,184 元偏低主要受车型结构影响。第 14 章分解显示价格端仅贡献 +1.3%，"
               "不建议先动系数——待补齐分车型风险分层数据后再定调整幅度。"),
        ("p0", "<strong>商业险赔付率专项</strong>：保定（100.2%）、张家口（116.4%）、唐山（88.7%）三地商业险简单赔付率远高于当地，先核查大案清单、车型构成与渠道来源，再决定是否收紧承保政策。"),
        ("p0", "<strong>出险率联动承保</strong>：交强出险率 45 家第 5 高、商业 16.22%，把赔付表现反馈到自主定价系数与续保筛选，避免“高赔付客户继续低价续保”。"),
        ("p1", "<strong>理赔时效复核</strong>：我司商业险案均支付周期 15.69 天，高于全省 14.34 天；排查万元以上案件的查勘定损与理算节点。"),
        ("p1", "<strong>未决结构</strong>：我司综合未决金额 9.74 亿元、案均未决 3.79 万元，与全省 3.76 万元基本持平，"
               "说明单案估损不高，问题在未决件数（2.57 万件、未决率 12.83%）与结案效率，而非单案高估。"),
        ("p2", "<strong>数据补充</strong>：如需形成闭环，建议增加我司分车种理赔交叉表、逐案明细（出险次数/金额分布）、理赔费用与准备金口径，以及 11 月最新周的理赔数据。"),
    ]:
        out.append(f"<div class='action {tag}'><div class='ah'><span class='pri {tag}'>{priority[tag]}</span></div>"
                   f"<p>{txt}</p></div>")

    out.append("<h2><span class='no'>17</span>并入主报告建议</h2>")
    out.append("<div class='callout'><span class='tag'>建议</span><p>"
               "若认可本专项口径，建议以「理赔质量与成因」章节并入月度主报告，"
               "保留核心结论 + 双险种总览 + 地市诊断 + 结构分解核心结论四块，其余明细留在专项报告。"
               "并入前需与主报告统一保费口径说明（平台保费与主表保费的口径差异）。</p></div>")

    # 18 出险率专项核查与结论复核（2026-11-20 新增）
    sp18 = dv.get("split", {})
    # 注意：循环变量 c 在 render 内已被复用（第 10 章），此处统一从 k 重新取，避免串味
    kq, kc = k.get("交强险", {}), k.get("商业险", {})
    me_q, me_c = kq["me"], kc["me"]
    mk_q, mk_c = kq["market"], kc["market"]
    old_freq = ((me_q["report"] + me_c["report"]) / (me_q["policies"] + me_c["policies"])
                if (me_q.get("policies") and me_c.get("policies")) else None)
    old_freq_mk = ((mk_q["report"] + mk_c["report"]) / (mk_q["policies"] + mk_c["policies"])
                   if (mk_q.get("policies") and mk_c.get("policies")) else None)
    sp_me = sp18.get("国寿财险", {}).get("指标", {})
    out.append("<h2><span class='no'>18</span>出险率口径说明与既有结论复核</h2>")
    out.append("<div class='callout'><span class='tag'>口径说明</span><p>"
               "本章说明报告中两个相近但口径不同的指标：<b>协会出险率</b>（源表直给，分母为报案车辆，含两次以内出险去重）"
               "与<b>报案频次</b>（报案件数÷签单件数，派生指标）。前者用于描述「多少车出险」，"
               "后者仅用于第 14 章简单赔付率的恒等式分解。报告已对两者统一命名，避免混用。</p></div>")

    out.append("<h3>18.1 出险率口径对照</h3>")
    rows18 = [
        ["交强险（协会直给）", _p(me_q["出险率"]), _p(mk_q["出险率"]), _dp(me_q["出险率"], mk_q["出险率"]),
         f"45 家第 {kq['ranks']['出险率'][0]} 高", "协会官方字段，源表 col35"],
        ["商业险（协会直给）", _p(me_c["出险率"]), _p(mk_c["出险率"]), _dp(me_c["出险率"], mk_c["出险率"]),
         f"45 家第 {kc['ranks']['出险率'][0]} 高", "协会官方字段，源表 col39"],
        ["综合（两险官方值加权）", _p(me["出险率"]), _p(mk["出险率"]), _dp(me["出险率"], mk["出险率"]),
         "派生", "核心结论采用，按两险签单件数加权，非协会字段"],
        ["综合报案频次（报案数÷签单数）", _p(old_freq), _p(old_freq_mk), _dp(old_freq, old_freq_mk),
         "派生", "即报案频次，用于第 14 章恒等式，非协会出险率"],
    ]
    out.append(H._tbl(["口径", "我司", "全省", "差", "我司排名", "性质与说明"], rows18,
                      total_flags=[False, False, True, False], numcols=[1, 2, 3]))
    out.append("<p class='note'>无论用哪套口径，我司出险频率均显著高于全省。"
               "协会口径下交强高 "
               f"{(me_q['出险率'] - mk_q['出险率']) * 100:+.2f}pp、商业高 {(me_c['出险率'] - mk_c['出险率']) * 100:+.2f}pp；"
               "派生报案频次下综合高 "
               f"{(old_freq - old_freq_mk) * 100:+.2f}pp。<b>方向一致，差异在数值口径。</b></p>")

    out.append("<h3>18.2 必须区分的两个概念：出险率 vs 报案频次</h3>")
    out.append("<div class='callout'><span class='tag'>重要</span><p>"
               "第 14 章残差拆分的「频率」用的是<b>报案频次＝报案件数÷签单件数</b>（我司 "
               f"{_p(sp_me.get('频率'))}），因为简单赔付率的精确恒等式 "
               "<b>简赔率 ＝ 报案频次 × 案均赔款 ÷ 件均保费</b> 必须用同一套报案口径才能严格相等。"
               "它与协会「出险率」（分母为报案车辆、含两次以内出险去重）不是同一指标，"
               "<b>两者并存不矛盾</b>：第 3、5 章及核心结论用协会出险率描述「多少车出险」，"
               "第 14 章用报案频次做数学分解。</p></div>")

    out.append("<h3>18.3 四项交叉验证结论复核</h3>")
    out.append("<p class='note'>此前给出四项独立交叉检验，<b>四项检验的输入变量均不含出险率</b>——"
               "V1 用结构预期与满期赔付率、V2 用满期赔付率的已决/未决拆分、V3 用结案进度×案均÷件均、V4 用满期赔付率时间序列。"
               "结论逐条复核如下。</p>")
    vf18 = vf0
    reg18 = vf18.get("regression", {})
    cf18 = vf18.get("counterfactual", {})
    id18 = vf18.get("identity", {}).get("国寿财险", {})
    idp18 = vf18.get("identity", {}).get("平安产险", {})
    sp18me = vf18.get("mature_split", {}).get("国寿财险", {})
    y18 = vf18.get("yoy", {})
    rows_v = [
        ["① 横截面回归：结构解释力",
         f"R²={(reg18.get('r2') or 0) * 100:.1f}%（{reg18.get('n', '—')} 家）",
         "成立（不变）",
         "输入＝结构预期赔付率 vs 满期赔付率，与出险率无关；六家结构预期仍集中在 "
         f"{min(seg.get(n, {}).get('结构预期赔付率', 0) or 0 for n in D.TARGETS) * 100:.2f}%–"
         f"{max(seg.get(n, {}).get('结构预期赔付率', 0) or 0 for n in D.TARGETS) * 100:.2f}%。"],
        ["② 反事实替换：未决 vs 已决",
         f"我司满期 {_p(sp18me.get('合计'))}＝已决 {_p(sp18me.get('已决'))}＋未决 {_p(sp18me.get('未决'))}；换平安未决后 {_p(cf18.get('平安产险', {}).get('换未决后'))}",
         "成立（不变）",
         "仅替换满期赔付率的已决/未决构成，与出险率无关；未决贡献仍约一半，是最大单一杠杆。"],
        ["③ 恒等式分解：案均 vs 件均",
         f"我司结案进度 {_p(id18.get('结案进度'))}、案均 {_v(id18.get('案均赔款'), 0)} 元、件均 {_v(id18.get('件均保费'), 0)} 元",
         "成立（不变）",
         "用报案口径的结案进度×案均÷件均，恒等式精确；与协会出险率无关。风格上案均偏高、件均偏低的方向结论不变。"],
        ["④ 时间稳健性：2025→2026",
         f"我司 {_p(y18.get('国寿财险', {}).get('2025'))}→{_p(y18.get('国寿财险', {}).get('2026'))}，全省 {_p(y18.get('全省', {}).get('2026'))}",
         "成立（不变）",
         "满期赔付率同口径时间序列，与出险率无关；方向改善但仍高于全省。"],
    ]
    out.append(H._tbl(["检验", "当前结果", "复核结论", "为何不受影响"], rows_v, numcols=[]))
    out.append("<div class='callout'><span class='tag'>复核结论</span><p>"
               "<b>四项检验全部成立。</b>「结构非主因、定价覆盖与理赔过程（尤其未决提转）为主因」的判断"
               "由结构分解、反事实替换、恒等式分解、时间对照四项独立检验共同支持。</p></div>")

    out.append("<h3>18.4 进一步分析原因的建议</h3>")
    out.append(H._tbl(["优先级", "要回答的问题", "用现有数据可做的分析", "需要的补充数据"], [
        ["P0", "未决高是低估、积压还是正常提转？",
         "用现有平台未决率（我司 "
         + _p((me_q["pending_cnt"] + me_c["pending_cnt"]) / (me_q["report"] + me_c["report"])
              if (me_q.get("report") and me_c.get("report")) else None)
         + "）与案均未决做粗略判断；用第 13 章反事实量化杠杆。",
         "我司自身按事故月/年的未决与结案进展三角、准备金评估口径——A 档，本单位可独立完成。"],
        ["P0", "出险频率偏高集中在哪些业务？",
         "用协会官方出险率（交强 " + _p(me_q["出险率"]) + "／商业 " + _p(me_c["出险率"])
         + "）与分险种、地市表下钻，定位高出险地市与险种。",
         "公司×车型×使用性质×新能源的签单件数、报案件数交叉表——B 档，需行业提供。"],
        ["P1", "高赔付是风险筛选还是价格不足？",
         "第 14 章残差拆分已给出可识别边界（风险端 "
         + f"{sp18.get('国寿财险', {}).get('风险端%', 0):+.2f}%"
         + "、价格端 " + f"{sp18.get('国寿财险', {}).get('价格端%', 0):+.2f}%"
         + "），但件均混有车型结构。",
         "同一风险分层下我司与同业的件均保费、折扣分布、出险率对标——B 档最小字段集。"],
        ["P1", "案均偏低、零结偏低说明什么？",
         "案均低 "
         + f"{kc['me']['case_avg']:,.0f}" + " vs " + f"{kc['market']['case_avg']:,.0f}" + " 元、零结占比 "
         + _p(kc["me"]["零结占比"]) + " vs " + _p(kc["market"]["零结占比"])
         + "（均低于全省），小额件占比与全省基本持平——指向小额高频但非大额堆积、非大量零结。",
         "逐案明细（事故号/VIN、出险次数、金额分布、结案状态）——验证是否拆分报案；现有汇总表无法识别拆案。"],
    ], numcols=[]))
    out.append("<p class='note'>A 档不依赖同业数据，建议先做；B 档需向数据提供方申请。"
               "详细字段清单见第 15 章。本次核查后，出险率相关的数据需求已从「补充项」升级为「P0 定位项」——"
               "因为官方出险率已确认我司显著偏高，下一步关键是定位到车型/使用性质层面。</p>")

    # ==================== 19 口径定义与数据能力边界（2026-11-20 业务问答增补）====================
    out.append("<h2><span class='no'>19</span>口径定义、数据能力边界与下一步数据清单</h2>")
    out.append("<p class='note'>本章回应业务复核提出的七个具体问题：综合赔付率怎么算、残差是什么、"
               "P0 要哪些字段、车型表能否推算全省出险率、风险端 23.20% 的定义、零结如何验证、"
               "以及结案周期/人伤等字段盘点。所有定义均给出精确公式，能力边界如实标注。</p>")

    # 19.1 综合赔付率
    out.append("<h3>19.1 综合赔付率是加权算出来的吗？——是，分子分母加总重算</h3>")
    out.append("<div class='callout'><span class='tag'>口径</span><p>"
               "源表只给<strong>单险种</strong>的简单/满期赔付率，没有「综合」行。报告的综合值是自算派生指标，"
               "用<strong>分子分母分别加总再相除</strong>（等价于按保费/满期保费加权，非线性算术平均）：</p>"
               "<p>· 综合简单赔付率 ＝ (交强结案金额＋商业结案金额) ÷ (交强签单保费＋商业签单保费)<br>"
               "· 综合满期赔付率 ＝ (交强已决满期＋商业已决满期＋交强未决满期＋商业未决满期) ÷ (交强满期保费＋商业满期保费)</p>"
               "<p>已验证：加权法与分子分母加总法结果完全一致（我司简单 83.29%、满期 74.23%；"
               "全省 65.22%／63.67%）。单险种值仍是源表直给，未改动。</p></div>")

    # 19.2 残差定义
    out.append("<h3>19.2 残差是什么？——报告里有两个不同的「残差」</h3>")
    out.append(H._tbl(["残差", "定义公式", "用途", "数值（我司）"], [
        ["结构残差（第12/13章）", "残差＝综合满期赔付率 − 结构预期赔付率；结构预期＝Σ(各板块保费权重×全省该板块满期赔付率)",
         "衡量「承保结构之外的赔付」，判断结构能否解释高赔付", "满期 74.23% − 结构预期约 62–64% ＝ 约 +10~12pp"],
        ["简赔差·对数残差（第14章）", "简赔差＝我司简单赔付率−全省；对其做恒等式分解：ln(我司/全省)拆成频率效应＋案均效应＋件均效应",
         "判断高赔付来自「风险端」还是「价格端」", "简赔差 +18.07pp（对数分解见 19.5）"],
    ], numcols=[]))
    out.append("<p class='note'>两者不是一回事：结构残差对标的是「按结构本该赔多少」，"
               "简赔对数残差对标的是「同样的赔付率由哪些因子构成」。结构预期是<strong>自定义分析指标，非协会官方口径</strong>。</p>")

    # 19.3 P0 字段
    out.append("<h3>19.3 P0「未决高」分析想用哪些字段？</h3>")
    out.append("<p>要判断未决高是<strong>低估、积压还是正常提转</strong>，按三角形理论需要的是"
               "<strong>事故月（或事故年）× 进展月</strong>的二维矩阵，每一项填该事故月在观察时点的累计已决赔款与累计未决赔款。"
               "只有这种发展三角才能算链梯进度、IBNR 与已完成因子。现有报表<strong>没有年度未决三角</strong>——"
               "只有时点的未决件数/金额，以及满期口径的已决/未决赔款，无法还原发展过程。</p>")
    out.append(H._tbl(["所需字段", "粒度", "用途", "现报表是否有"], [
        ["事故日期/事故年月", "逐案", "构造发展三角的行轴", "无"],
        ["报案日期、立案日期、结案日期", "逐案", "计算结案周期、区分报案/立案/结案进度", "无（只有汇总的案均支付周期）"],
        ["累计已决赔款（按事故月×进展月）", "三角单元", "链梯法/ Bornhuetter-Ferguson 估计最终赔款", "无"],
        ["累计未决赔款（按事故月×进展月）", "三角单元", "判断准备金充足性与提转趋势", "无（只有时点值）"],
        ["准备金评估口径、 kasus/IBNR 拆分", "公司口径", "区分个案准备金与 IBNR", "无"],
    ], numcols=[]))

    # 19.4 车型表能力
    out.append("<h3>19.4 能否用各车型出险率推算全省？——表里没有出险率，但可部分近似</h3>")
    out.append("<p class='note'>核查车辆种类表（交强/商业各 18 行）：确实<strong>有使用性质、签单件数、签单保费、已决件数/金额、简单赔付率、满期保费、满期赔付率</strong>，"
               "但<strong>没有报案件数、没有出险率列</strong>。所以「各车型的出险率」在现有表里取不到。"
               "可以用「已决件数÷签单件数」构造一个<strong>结案频率</strong>代理，但它≠协会出险率（分母口径不同），"
               "且车型表已决件数只覆盖公司地市表结案数的 79%（交强）/62%（商业），口径不完整。</p>")
    out.append(H._tbl(["口径对比", "我司/全省数值", "说明"], [
        ["协会官方出险率（公司地市表）", "交强 11.06% / 商业 14.10%（全省）", "权威口径，分母为报案车辆"],
        ["报案频次＝报案数÷签单数", "交强 12.07% / 商业 15.94%（全省）", "派生口径，用于残差恒等式"],
        ["结案频率＝已决件数÷签单数（车型表）", "交强 8.81% / 商业 8.76%（全省）", "车型表无报案件数，只能算结案频率；覆盖不全，仅供参考"],
    ], numcols=[]))
    out.append("<p>可行的替代路径：<strong>结构预期已经在做</strong>——用主表我司各板块保费权重 × 平台全省该板块赔付率，"
               "反推「按结构该赔多少」，这正是第 12/13 章的方法。若要看「车型维度的出险率差异」，"
               "需要行业提供公司×车型×使用性质的<strong>报案件数与签单件数交叉表</strong>（B 档），现有表无法还原。</p>")

    # 19.5 风险端 23.2%
    _sp19 = dv.get("split", {}).get("国寿财险", {})
    _ind19 = _sp19.get("指标", {})
    out.append("<h3>19.5 风险端 23.20% 是什么定义？</h3>")
    out.append("<div class='callout'><span class='tag'>定义</span><p>"
               "它来自简单赔付率的<strong>对数恒等式分解</strong>。因为 简赔率 ＝ 频率 × 案均 ÷ 件均，取对数后："
               "ln(我司简赔/全省简赔) ＝ ln(我司频率/全省频率) ＋ ln(我司案均/全省案均) − ln(我司件均/全省件均)。"
               "把前两项（频率＋案均）归为<strong>风险端</strong>，最后一项（−件均）归为<strong>价格端</strong>。</p>"
               "<p>我司实测：频率效应 "
               + f"{_sp19.get('频率效应%', 0):+.2f}% ＋ 案均效应 {_sp19.get('案均效应%', 0):+.2f}% ＝ 风险端 {_sp19.get('风险端%', 0):+.2f}%；"
               + "价格端（−件均） " + f"{_sp19.get('价格端%', 0):+.2f}%。二者合计 "
               + f"{_sp19.get('风险端%', 0) + _sp19.get('价格端%', 0):+.2f}% ≈ 我司简赔超出全省的对数幅度。</p>"
               "<p><strong>边界提醒：</strong>这里的「频率」是报案频次（报案数÷签单数），不是协会出险率；"
               "「案均」含未决估计影响，「件均」混有车型结构。所以风险端 23.20% 只能说"
               "<strong>「赔付高出主要伴随高频+高案均，而非低价」</strong>，不能直接等同于「风险筛选不足 23.20%」——"
               "严格拆分风险筛选 vs 定价不足需要逐单风险分层数据（见 19.6 / 第15章）。</p></div>")

    # 19.6 零结验证 + 字段盘点
    out.append("<h3>19.6 零结如何验证小额了结/拆分报案？结案周期与人伤字段盘点</h3>")
    out.append("<p class='note'>商业险零结占比：我司 <strong>" + _p(kc["me"]["零结占比"]) + "</strong>、全省 <strong>"
               + _p(kc["market"]["零结占比"]) + "</strong>——我司<strong>低于</strong>全省 "
               + f"{abs((kc['me']['零结占比'] - kc['market']['零结占比']) * 100):.2f}pp。"
               "口径＝零结案件数÷结案件数（交强取源表对应列，商业取零结案件数列）。</p>")
    out.append(H._tbl(["问题", "现有数据能否验证", "依据/字段", "要彻底验证需补充"], [
        ["是否存在大量小额了结", "部分可", "源表已有小额分层：交强 col29(两千及以下)、商业 col32/33(万元/五千及以下)。我司正常结案中万元以下占 "
         + _p(kc["me"].get("小额占比")) + "、全省 " + _p(kc["market"].get("小额占比")) + "，基本持平", "逐案金额分布（判断是否有异常集中于阈值下）"],
        ["是否存在拆分报案", "不能", "源表无任何事故关联字段，无法识别同一事故多次报案", "逐案的事故号/VIN/出险时间/报案号，做同源归并"],
        ["结案周期", "部分可", "源表有「案均报案支付周期」：交强(两千及以下)、商业(万元及以下/五千及以下)三档。我司商业 "
         + f"{kc['me']['days_avg']:.1f}天 vs 全省 {kc['market']['days_avg']:.1f}天，为六家最慢", "逐案报案→结案日期，做周期分布与分位数"],
        ["人伤案件", "不能", "公司地市表、车型表均<strong>无人伤标识/人伤赔款</strong>字段", "案件级人伤标志、人伤赔款金额、人伤占比"],
    ], numcols=[]))
    out.append("<p>我司结案率 92.7%（高于全省 89.0%，但低于平安 95.9%/阳光 99.2%/中华 94.2%，属中上）；"
               "真正突出的是<strong>未决率 12.8%（六家最高）</strong>与<strong>支付周期 15.7 天（六家最慢）</strong>。"
               "「结案率不低」的判断成立，但时效与未决仍有改善空间。</p>")

    # 19.7 还需要什么
    out.append("<h3>19.7 还有哪些要进一步分析？需要业务提供什么？</h3>")
    out.append(H._tbl(["优先级", "建议分析/需求", "用途", "提供方可否自取"], [
        ["P0", "公司自身未决发展三角（事故月×进展月的已决/未决）", "判断未决高是低估/积压/正常提转，量化 IBNR", "本单位系统可提取，A 档"],
        ["P0", "公司×车型×使用性质×新能源的报案件数与签单件数交叉表", "把高出险率定位到具体业务，替代车型表缺失的出险率", "需行业数据，B 档"],
        ["P1", "逐案明细：事故号/VIN、出险/报案/立案/结案日期、结案金额、零结标志、人伤标志", "验证拆分报案、小额了结、周期分布、人伤影响", "本单位/行业逐案库"],
        ["P1", "同风险分层的我司 vs 同业件均保费与折扣分布", "严格区分风险筛选不足与定价不足", "需行业逐单或分层汇总，B 档"],
        ["P2", "分险种手续费率、自主定价系数分布", "把价格端 +1.26% 的边界进一步收窄", "主表已有均值，分布需补充"],
    ], numcols=[]))

    # 19.8 字段级清单（可直接转发数据提供方）
    out.append("<h3>19.8 四类数据的字段级清单（可直接转发数据提供方）</h3>")
    out.append("<p class='note'>以下字段清单按「必需 / 核心 / 建议 / 可选」标注优先级。"
               "A、C 档本单位系统可取，B、D 档需行业协同。"
               "<b>每类都给出一条「口径陷阱」</b>——这是最容易出错、导致数据取回来却用不上的地方。</p>")
    for req in DATA_REQUEST_FIELDS:
        out.append(f"<h4>{req['code']}｜{req['name']}</h4>")
        out.append("<div class='callout'><span class='tag'>口径陷阱</span><p>" + req["tip"] + "</p></div>")
        out.append(H._tbl(["字段名", "类型/格式", "口径与取值说明", "必需性", "能回答什么"],
                          req["fields"], numcols=[]))
        out.append("<p class='note'><b>拿到后可做：</b>" + req["analysis"] + "</p>")

    out.append("<div class='callout'><span class='tag'>优先级建议</span><p>"
               "<b>若只能先要一样，选 C 档逐案明细</b>——本单位可取、一次到位，拆案/周期/人伤/金额四方面大半能验证。"
               "其次 A 档未决三角（注意要多期快照）。B 档交叉表用于把高出险率定位到车型，"
               "D 档分层对标用于严格切分风险与价格，这两类需行业协同。"
               "<b>交付格式</b>：长表优先、无合并单元格；金额统一「元」、件数用整数；"
               "VIN/车牌可哈希脱敏；时间口径对齐 2026-01-01 至 10-31；明确是否含零结与注销案件。</p></div>")

    # 19.9 指标计算公式清单
    out.append("<h3>19.9 报告指标计算公式一览</h3>")
    out.append("<p class='note'>报告共用到六大类指标。<b>「官方」</b>为源表直给，<b>「派生/加权」</b>为按件数或金额汇总计算，"
               "<b>「自定义」</b>是本报告为成因评估构造的分析指标（非协会官方口径，仅供定位方向）。"
               "下表列出每一项的计算公式与性质，便于复核。</p>")
    _frows = []
    for name, formula, nature, desc in METRIC_FORMULAS:
        if formula is None:
            _frows.append([f"<b>{name}</b>", "", "", ""])
        else:
            _frows.append([name, formula, nature, desc])
    out.append(H._tbl(["指标", "计算公式", "性质", "说明"], _frows, numcols=[]))
    out.append("<div class='callout'><span class='tag'>重要提示</span><p>"
               "<b>结构预期赔付率、结构残差、风险端/价格端、反事实替换等均为本报告自定义分析指标，不是协会官方口径</b>，"
               "作用是把高赔付定位到「结构→定价→理赔过程」的方向，不能作为精算定价或准备金评估的直接参数。"
               "对数分解中「风险端」的案均含未决估计、「价格端」的件均混有车型结构，"
               "严格拆分需第 19.8 节 B/D 档分层数据。</p></div>")

    out.append("</div></body></html>")
    return "".join(out)


def render_mobile(R):
    """理赔专项分析手机版：底部 7 标签，含独立的「建议」页放 P0/P1 优化建议。"""
    me, mk = R["total"]["me"], R["total"]["market"]
    k = R["kinds"]
    q, c = k.get("交强险", {}), k.get("商业险", {})
    dv = R.get("drivers", {})
    vf = dv.get("verify", {})
    sp = dv.get("split", {})
    me_sp = sp.get("国寿财险", {})
    iv = R.get("interval", {})
    period = iv.get("本期累计", "2026-01-01 至 2026-10-31")
    plain = lambda s: str(s).replace("<b>", "").replace("</b>", "")

    def card(title, body):
        return f"<div class='card'><div class='h'>{title}</div>{body}</div>"

    def tbl(headers, rows):
        th = "".join(f"<th>{h}</th>" for h in headers)
        tb = "".join("<tr>" + "".join(f"<td>{x}</td>" for x in r) + "</tr>" for r in rows)
        return f"<div class='table-wrap'><table><thead><tr>{th}</tr></thead><tbody>{tb}</tbody></table></div>"

    def kpi(v, lab, cls=""):
        return f"<div class='kpi'><div class='v {cls}'>{v}</div><div class='l'>{lab}</div></div>"

    out = [
        "<!DOCTYPE html><html lang='zh-CN'><head><meta charset='UTF-8'>",
        "<meta name='viewport' content='width=device-width,initial-scale=1.0,viewport-fit=cover'>",
        "<title>车险理赔专项分析（手机版）</title><style>", H.MOBILE_CSS, "</style></head><body>",
        "<div class='m-top'><div class='t'>车险理赔专项分析 · 手机版</div>",
        "<div class='s'>2026年10月 · 年累计至10/31 ｜ 国寿财险 vs 全省45家 ｜ 数据仅存本机</div></div>",
        "<div class='m-wrap'>",
    ]

    # ---------- 概览 ----------
    out.append("<div class='m-panel active' id='p-overview'>")
    out.append("<div class='sum'><div class='st'>核心结论</div>"
               "<div class='lead'>我司赔付率显著高于全省，但<b>案均金额反而更低、零结并不偏高</b>——"
               "高赔付来自<b>出险频率高 + 未决提转重 + 支付周期长</b>，而非大额赔案堆积。"
               "结构只能解释一小部分，主因在定价覆盖与理赔过程。</div></div>")
    out.append("<div class='kpis'>")
    out.append(kpi(_p(me["出险率"]), "综合出险率(加权)<br>全省 " + _p(mk["出险率"]), "warn"))
    out.append(kpi(_p(me["简单赔付率"]), "综合简单赔付率<br>全省 " + _p(mk["简单赔付率"]), "warn"))
    out.append(kpi(_p(me["满期赔付率"]), "综合满期赔付率<br>全省 " + _p(mk["满期赔付率"]), "warn"))
    out.append(kpi(f"{c['me']['days_avg']:.1f}天", "商业支付周期<br>全省 " + f"{c['market']['days_avg']:.1f}天", "gold"))
    out.append("</div>")
    out.append(card("关键画像", "<div class='note'>" +
                    "① 出险频率高：交强 " + _p(q["me"]["出险率"]) + "、商业 " + _p(c["me"]["出险率"]) + "，均高于全省；<br>"
                    "② 案均低：商业 " + f"{c['me']['case_avg']:,.0f}" + " vs 全省 " + f"{c['market']['case_avg']:,.0f}" + " 元；<br>"
                    "③ 零结不高：商业 " + _p(c["me"]["零结占比"]) + " vs 全省 " + _p(c["market"]["零结占比"]) + "；<br>"
                    "④ 未决率 12.8%（六家最高）、支付周期 15.7 天（六家最慢）。</div>"))
    out.append("</div>")

    # ---------- 双险 ----------
    out.append("<div class='m-panel' id='p-kind'>")
    rows = []
    for label, a, b2 in [("交强险", q["me"], q["market"]), ("商业险", c["me"], c["market"])]:
        rows.append([label, _p(a["出险率"]), _p(b2["出险率"]), _p(a["简单赔付率"]),
                     _p(b2["简单赔付率"]), _p(a["满期赔付率"]), _p(b2["满期赔付率"])])
    out.append(card("我司 vs 全省（分险种）",
                    tbl(["险种", "我司出险", "全省出险", "我司简赔", "全省简赔", "我司满期", "全省满期"], rows)))
    rows2 = []
    for label, a, b2 in [("交强险", q["me"], q["market"]), ("商业险", c["me"], c["market"])]:
        rows2.append([label, _p(a["结案率"]), _p(b2["结案率"]), _p(a["零结占比"]),
                      _p(b2["零结占比"]), f"{a['case_avg']:,.0f}", f"{b2['case_avg']:,.0f}"])
    out.append(card("案件质量（分险种）",
                    tbl(["险种", "我司结案率", "全省结案率", "我司零结", "全省零结", "我司案均", "全省案均"], rows2)))
    out.append("</div>")

    # ---------- 同业 ----------
    out.append("<div class='m-panel' id='p-peer'>")
    comb = dv.get("combined", {}) or R.get("drivers", {}).get("combined", {})
    prows = []
    for n in D.TARGETS:
        v = comb.get(n, {})
        prows.append([D.DISPLAY.get(n, n), _p(v.get("综合出险率")), _p(v.get("综合简单赔付率")),
                      _p(v.get("综合满期赔付率")), _p(v.get("综合未决率"))])
    prows.append(["全省", _p(mk["出险率"]), _p(mk["简单赔付率"]), _p(mk["满期赔付率"]),
                  _p(comb.get("全省", {}).get("综合未决率"))])
    out.append(card("六家重点对标（综合口径）",
                    tbl(["主体", "出险率", "简赔率", "满期率", "未决率"], prows)))
    out.append("<div class='note'>对标主体：人保、太保、平安、阳光、中华联合。综合指标为两险加权派生口径。</div>")
    out.append("</div>")

    # ---------- 成因 ----------
    out.append("<div class='m-panel' id='p-cause'>")
    reg = vf.get("regression", {})
    cf = vf.get("counterfactual", {})
    idn = vf.get("identity", {}).get("国寿财险", {})
    out.append(card("四项交叉验证", "<div class='note'>" +
                    "① 横截面回归 R²=" + f"{(reg.get('r2') or 0)*100:.1f}%" + "，结构解释力弱；<br>"
                    "② 反事实：换平安未决后满期降至 " + _p(cf.get("平安产险", {}).get("换未决后")) + "；<br>"
                    "③ 恒等式：案均 " + _v(idn.get("案均赔款"), 0) + " 元偏高、件均 " + _v(idn.get("件均保费"), 0) + " 元偏低；<br>"
                    "④ 时间：2025→2026 满期改善但仍高于全省。<br><b>结论：结构非主因，定价覆盖与理赔过程为主因。</b></div>"))
    out.append(card("残差拆分（风险端 vs 价格端）", "<div class='note'>" +
                    "简赔差 " + f"{me_sp.get('简赔差pp',0):+.2f}" + "pp 对数分解为：频率效应 " +
                    f"{me_sp.get('频率效应%',0):+.2f}% ＋ 案均效应 {me_sp.get('案均效应%',0):+.2f}% ＝ 风险端 " +
                    f"{me_sp.get('风险端%',0):+.2f}%；价格端（−件均）{me_sp.get('价格端%',0):+.2f}%。"
                    "<br>风险端为主，但案均含未决、件均混结构，严格拆分需分层数据。</div>"))
    out.append("</div>")

    # ---------- 口径 ----------
    out.append("<div class='m-panel' id='p-caliber'>")
    out.append(card("关键口径", "<div class='note'>" +
                    "· 出险率：协会直给，分母为报案车辆（去重）；<br>"
                    "· 报案频次：报案件数÷签单件数，仅用于第14章恒等式；<br>"
                    "· 综合赔付率：分子分母加总重算（按保费加权），非算术平均；<br>"
                    "· 满期赔付率：取源表 2026 年列；<br>"
                    "· 零结占比：零结案件数÷结案件数；<br>"
                    "· 结构预期/残差/风险端/价格端/反事实：本报告自定义分析指标，非官方口径。</div>"))
    out.append("<div class='callout'><span class='tag'>数据缺口</span>"
               "无逐案明细、无人伤标识、无事故月×进展月未决三角、无分车型出险率；详见「建议」页。</div>")
    out.append("</div>")

    # ---------- 建议（P0/P1）----------
    out.append("<div class='m-panel' id='p-advice'>")
    out.append("<div class='sum'><div class='st'>下一步优化建议</div>"
               "<div class='lead'>按优先级排列：<b>P0</b> 先做，<b>P1</b> 随后。"
               "A/C 档本单位可取，B/D 档需行业协同。</div></div>")
    advice = [
        ("p0", "未决性质诊断", "公司自身未决发展三角（事故月×进展月的已决/未决），判断未决高是低估、积压还是正常提转，量化 IBNR。", "本单位系统可提取·A档"),
        ("p0", "高出险定位", "公司×车型×使用性质×新能源的报案件数/签单件数交叉表，把高出险率定位到具体业务。", "需行业数据·B档"),
        ("p1", "逐案明细", "事故号/VIN、各节点日期、金额、零结/人伤标志，验证拆案、周期分布、人伤影响。", "本单位/行业逐案库·C档"),
        ("p1", "风险vs价格切分", "同风险分层的件均保费/折扣/基准纯风险保费对标，严格区分风险筛选不足与定价不足。", "需行业分层·D档"),
        ("p1", "时效专项", "排查万元以上案件的查勘定损与理算节点，我司商业支付周期 15.7 天为六家最慢。", "本单位理赔系统"),
        ("p2", "字段补充", "手续费率与定价系数分布，把价格端边界进一步收窄。", "主表均值已有·分布待补"),
    ]
    for tag, title, body, src in advice:
        out.append(f"<div class='act {tag}'><div class='ah'><span class='pri {tag}'>{tag.upper()}</span>"
                   f"<span class='at'>{title}</span></div><div class='kv'>{body}</div>"
                   f"<div class='kv'><b>来源</b>{src}</div></div>")
    out.append("<div class='note'>若只能先要一样，选「逐案明细」——本单位可取、一次到位，"
               "拆案/周期/人伤/金额四方面大半能验证。字段级清单见桌面版第 19.8 节与 Excel 第 20/21 表。</div>")
    out.append("</div>")

    # ---------- 公式 ----------
    out.append("<div class='m-panel' id='p-formula'>")
    out.append("<div class='note'>六大类指标公式。官方=源表直给；加权/派生=汇总计算；自定义=本报告评估指标。</div>")
    for name, formula, nature, desc in METRIC_FORMULAS:
        if formula is None:
            out.append(f"<div class='subh'>{plain(name)}</div>")
        else:
            out.append(f"<div class='act'><div class='at'>{name} <span class='badge'>{nature}</span></div>"
                       f"<div class='kv'>{plain(formula)}</div><div class='kv'>{plain(desc)}</div></div>")
    out.append("</div>")

    # ---------- 底部标签栏 ----------
    tabs = [("p-overview", "概", "概览"), ("p-kind", "险", "双险"), ("p-peer", "同", "同业"),
            ("p-cause", "因", "成因"), ("p-caliber", "径", "口径"), ("p-advice", "建议", "建议"),
            ("p-formula", "式", "公式")]
    out.append("<div class='tabbar'>" + "".join(
        f"<div class='tb{' on' if i == 0 else ''}' data-p='{pid}'><span class='ic'>{ic}</span><span>{lb}</span></div>"
        for i, (pid, ic, lb) in enumerate(tabs)) + "</div>")
    out.append("""<script>
document.querySelectorAll('.tb').forEach(function(b){b.addEventListener('click',function(){
  document.querySelectorAll('.tb').forEach(function(x){x.classList.remove('on')});
  document.querySelectorAll('.m-panel').forEach(function(x){x.classList.remove('active')});
  b.classList.add('on');
  var el=document.getElementById(b.getAttribute('data-p')); if(el)el.classList.add('active');
  window.scrollTo(0,0);
});});
</script>""")
    out.append("</div></body></html>")
    return "".join(out)


def to_excel(R, path):
    me, mk = R["total"]["me"], R["total"]["market"]
    core = []
    for label, a, b2 in [("交强险", R["kinds"]["交强险"]["me"], R["kinds"]["交强险"]["market"]),
                         ("商业险", R["kinds"]["商业险"]["me"], R["kinds"]["商业险"]["market"]),
                         ("综合", me, mk)]:
        core.append([label, a["premium"], b2["premium"], a["出险率"], b2["出险率"],
                     a["简单赔付率"], b2["简单赔付率"], a["满期赔付率"], b2["满期赔付率"],
                     a["结案率"], b2["结案率"], a["case_avg"] if "case_avg" in a else None,
                     a["days_avg"] if "days_avg" in a else None])
    comp = []
    for kind, b in R["kinds"].items():
        for r in b["companies"]:
            comp.append([kind, r["公司"], "我司" if r["公司"] == K.ME else "",
                         r["premium"], r["report"], r["close"], r["出险率"],
                         r["简单赔付率"], r["满期赔付率"], r["case_avg"], r["days_avg"]])
    city = [[r["险种"], r["地市"], r["我司保费"], r["当地保费"], r["我司出险率"], r["当地出险率"],
             r["出险差"], r["我司赔付率"], r["当地赔付率"], r["赔付差"]] for r in R["tables"]["city"]]
    cart = [[r["险种"], r["车辆种类"], r["使用性质"], r["签单保费25"], r["签单保费26"],
             r["满期赔付率25"], r["满期赔付率26"], r["满期赔付率变化"]] for r in R["tables"]["cartype"]]
    notes = [
        ["数据源", R["source"]], ["统计区间", R["interval"].get("本期累计", "")],
        ["口径", "年度累计（2026-01-01 至 2026-10-31）；出险率/赔付率/案均/时效取源表直给值，结案率等为派生；"
                 "综合出险率＝两险官方出险率按件数加权（非报案件数÷签单件数）"],
        ["排名", "按指标由高到低，名次越靠前数值越高（赔付率高=差）"],
        ["限制", "平台口径与承保主表保费略有差异；无逐案明细与理赔费用；无最新周理赔数据"],
        ["综合指标", "两险种件数/金额汇总后计算；综合支付周期按报案件数加权"],
    ]
    dv = R.get("drivers", {})
    claims = dv.get("claims", {})
    comb = dv.get("combined", {})
    seg = dv.get("segments", {})
    mstr = dv.get("main", {})
    fuel = dv.get("fuel", {})
    wk = dv.get("week", {})
    peer, stru, weekrows = [], [], []
    for n in D.TARGETS:
        s, f = mstr.get(n, {}), fuel.get(n, {})
        cl, cb, sg = claims.get(n, {}), comb.get(n, {}), seg.get(n, {})
        a, b2 = cl.get("交强险", {}), cl.get("商业险", {})
        peer.append([D.DISPLAY[n], s.get("签单年保费"), s.get("家用车占比"), s.get("新能源占比"),
                     s.get("营业货车占比"), f.get("燃油保费占比"), s.get("自主定价系数"),
                     s.get("折扣率均值"), a.get("满期赔付率"), b2.get("满期赔付率"),
                     cb.get("综合满期赔付率"), cb.get("综合出险率"), cb.get("综合未决率"),
                     a.get("立案率"), b2.get("立案率"), a.get("结案率"), b2.get("结案率"),
                     a.get("支付周期"), b2.get("支付周期")])
        exp = sg.get("结构预期赔付率")
        act = cb.get("综合满期赔付率")
        stru.append([D.DISPLAY[n], exp, act, (act - exp) if exp is not None and act is not None else None,
                     sg.get("覆盖权重")])
        w = wk.get(n, {})
        old, new = s.get("新能源渗透(家用)"), w.get("周表新能源渗透")
        weekrows.append([D.DISPLAY[n], old, new, (new - old) if old is not None and new is not None else None])

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        pd.DataFrame(core, columns=["险种", "我司保费(元)", "全省保费(元)", "我司出险率", "全省出险率",
                                    "我司简单赔付率", "全省简单赔付率", "我司满期赔付率", "全省满期赔付率",
                                    "我司结案率", "全省结案率", "我司案均结案(元)", "我司支付周期(天)"]).to_excel(
            xw, sheet_name="00_核心指标", index=False)
        pd.DataFrame(comp, columns=["险种", "公司", "标记", "签单保费(元)", "报案件数", "结案件数",
                                    "出险率", "简单赔付率", "满期赔付率", "案均结案金额(元)",
                                    "案均支付周期(天)"]).to_excel(xw, sheet_name="01_公司对标45家", index=False)
        pd.DataFrame(city, columns=["险种", "地市", "我司保费(元)", "当地保费(元)", "我司出险率",
                                    "当地出险率", "出险率差", "我司简单赔付率", "当地简单赔付率",
                                    "赔付率差"]).to_excel(xw, sheet_name="02_地市诊断", index=False)
        pd.DataFrame(cart, columns=["险种", "车辆种类", "使用性质", "签单保费25(元)", "签单保费26(元)",
                                    "满期赔付率25", "满期赔付率26", "同比变化"]).to_excel(
            xw, sheet_name="03_车型赔付", index=False)
        pd.DataFrame(notes, columns=["项目", "说明"]).to_excel(xw, sheet_name="04_口径说明", index=False)
        pd.DataFrame(peer, columns=[
            "主体", "年保费(元)", "家用车占比", "新能源占比", "营业货车占比", "燃油保费占比",
            "自主定价系数", "折扣率均值", "交强满期赔付率", "商业满期赔付率", "综合满期赔付率",
            "综合出险率", "综合未决率", "交强立案率", "商业立案率", "交强结案率", "商业结案率",
            "交强支付周期(天)", "商业支付周期(天)"]).to_excel(xw, sheet_name="05_六家同业对标", index=False)
        pd.DataFrame(stru, columns=["主体", "结构预期赔付率", "实际综合满期赔付率", "残差", "结构覆盖权重"]).to_excel(
            xw, sheet_name="06_结构分解", index=False)
        pd.DataFrame(weekrows, columns=["主体", "10月新能源渗透", "最新周渗透", "变化"]).to_excel(
            xw, sheet_name="07_周表结构对照", index=False)
        vf = dv.get("verify", {})
        cfrows = []
        for n, v in vf.get("counterfactual", {}).items():
            cfrows.append([D.DISPLAY.get(n, n), v["未决率"], v["换未决后"], v["未决效应"],
                           v["已决率"], v["换已决后"], v["已决效应"], v["合计"]])
        pd.DataFrame(cfrows, columns=["对标主体", "其未决满期率", "我司换未决后满期", "未决效应",
                                      "其已决满期率", "我司换已决后满期", "已决效应", "对标主体合计满期"]).to_excel(
            xw, sheet_name="08_反事实验证", index=False)
        idrows = []
        for n, v in vf.get("identity", {}).items():
            idrows.append([D.DISPLAY.get(n, n), v["结案进度"], v["案均赔款"], v["件均保费"],
                           v["简单赔付率"], v["恒等式复算"]])
        pd.DataFrame(idrows, columns=["主体", "结案进度", "案均赔款(元)", "件均保费(元)",
                                      "简单赔付率", "恒等式复算"]).to_excel(
            xw, sheet_name="09_恒等式分解", index=False)
        yoyrows = []
        for n, v in vf.get("yoy", {}).items():
            yoyrows.append([D.DISPLAY.get(n, n), v["2025"], v["2026"], v["变化"]])
        pd.DataFrame(yoyrows, columns=["主体", "2025满期赔付率", "2026满期赔付率", "变化"]).to_excel(
            xw, sheet_name="10_时间稳健性", index=False)
        resrows = [[D.DISPLAY.get(r["公司"], r["公司"]), r["残差"]]
                   for r in vf.get("residuals", [])]
        pd.DataFrame(resrows, columns=["主体", "实际减结构预期残差"]).to_excel(
            xw, sheet_name="11_41家残差排名", index=False)
        sp = dv.get("split", {})
        sprows = []
        for n in D.TARGETS:
            v = sp.get(n, {})
            sprows.append([D.DISPLAY[n], v.get("简赔差pp"), v.get("频率效应%"),
                           v.get("案均效应%"), v.get("风险端%"), v.get("件均效应%")])
        pd.DataFrame(sprows, columns=["主体", "简赔差pp(vs全省)", "频率效应%", "案均效应%",
                                      "风险端%", "价格端%"]).to_excel(
            xw, sheet_name="12_残差风险价格拆分", index=False)
        pd.DataFrame(dv.get("data_needs", []),
                     columns=["要回答的问题", "需要的数据", "具体字段/粒度", "为什么现有数据不够"]).to_excel(
            xw, sheet_name="13_数据需求清单", index=False)
        cov = dv.get("coverage", {})
        ratio_rows = [[r["公司"], round(r["分车型"] / 1e8, 3), round(r["主表"] / 1e8, 3),
                       round(r["比值"] * 100, 1), r.get("备注", "")] for r in cov.get("ratios", [])]
        pd.DataFrame(ratio_rows, columns=["主体", "分车型保费(亿)", "主表年签单(亿)",
                                          "分车型/主表(%)", "备注"]).to_excel(
            xw, sheet_name="14_分车型覆盖比值", index=False)
        cv = cov.get("vehicles", {})
        veh_rows = [[v, round(p / 1e8, 4), round(share * 100, 3)]
                    for v, p, share in cv.get("缺失车型", [])]
        pd.DataFrame(veh_rows, columns=["我司未报车型", "全行业保费(亿)", "占全行业(%)"]).to_excel(
            xw, sheet_name="15_我司缺失车型", index=False)
        city_rows = [[c, d["我司区县数"], d["全省区县数"],
                      round(d["我司保费"] / 1e8, 3), round(d["全省保费"] / 1e8, 3)]
                     for c, d in cov.get("cities", {}).items()]
        pd.DataFrame(city_rows, columns=["地市", "我司区县数", "全省区县数",
                                         "我司保费(亿)", "全省保费(亿)"]).to_excel(
            xw, sheet_name="16_区县覆盖明细", index=False)
        cal = dv.get("caliber", {})
        cal_rows = []
        for label, v in cal.items():
            for kn, x in v.get("险种", {}).items():
                cal_rows.append([label, kn, x["行数"], round(x["件数"]),
                                 round(x["保费"] / 1e8, 3), round(x["件均"]),
                                 round(x["基础件均"]), round(x["本月保费"] / 1e8, 3)])
            cal_rows.append([label, "合计", v["行数"], "", round(v["累计保费"] / 1e8, 3),
                             "", "", round(v["本月保费"] / 1e8, 3)])
        pd.DataFrame(cal_rows, columns=["主体", "险种", "行数", "件数", "累计保费(亿)",
                                        "件均(元)", "基础件均(元)", "本月保费(亿)"]).to_excel(
            xw, sheet_name="17_口径核查证据", index=False)
        # 18 出险率口径核查（2026-11-20 新增）
        tme, tmk = R["total"]["me"], R["total"]["market"]
        qx, cx = R["kinds"]["交强险"], R["kinds"]["商业险"]
        of_me = (qx["me"]["report"] + cx["me"]["report"]) / (qx["me"]["policies"] + cx["me"]["policies"])
        of_mk = (qx["market"]["report"] + cx["market"]["report"]) / (qx["market"]["policies"] + cx["market"]["policies"])
        freq_rows = [
            ["交强险出险率(协会直给)", qx["me"]["出险率"], qx["market"]["出险率"], "协会官方字段col35"],
            ["商业险出险率(协会直给)", cx["me"]["出险率"], cx["market"]["出险率"], "协会官方字段col39"],
            ["综合出险率(两险官方值加权)", tme["出险率"], tmk["出险率"], "本版采用·派生非协会字段"],
            ["综合报案频次(报案数÷签单数)", of_me, of_mk, "派生·用于第14章恒等式，非协会出险率"],
            ["残差拆分用报案频次", sp["国寿财险"]["指标"]["频率"], sp["全省"]["指标"]["频率"],
             "第14章恒等式用·口径正确保留"],
        ]
        pd.DataFrame(freq_rows, columns=["指标", "我司", "全省", "说明"]).to_excel(
            xw, sheet_name="18_出险率口径核查", index=False)
        # 19 小额案件与零结结构
        zc_rows = []
        for kind in ("交强险", "商业险"):
            b = R["kinds"][kind]
            for who, label in (("me", "我司"), ("market", "全省")):
                v = b[who]
                zc_rows.append([
                    kind, label, v.get("close"), v.get("zero"), v.get("零结占比"),
                    v.get("小额占比"), v.get("小额占比5k"), v.get("case_avg"), v.get("days_avg"),
                    "零结取col34(商业)/col30(交强); 小额分层源表col29/32/33",
                ])
        pd.DataFrame(zc_rows, columns=["险种", "主体", "结案件数", "零结案件数", "零结占比",
                                       "小额占比(正常结案)", "小额占比5k(商业)", "案均结案金额(元)",
                                       "案均支付周期(天)", "口径说明"]).to_excel(
            xw, sheet_name="19_小额与零结结构", index=False)
        # 20 数据需求字段清单（2026-11-20 新增，可直接转发数据提供方）
        req_rows, req_notes = [], []
        _strip = lambda s: re.sub(r"</?b>", "", s or "")
        for req in DATA_REQUEST_FIELDS:
            for f in req["fields"]:
                req_rows.append([req["code"], req["name"], f[0], f[1], _strip(f[2]), f[3], _strip(f[4])])
            req_notes.append([req["code"], req["name"], _strip(req["tip"]), _strip(req["analysis"])])
        pd.DataFrame(req_rows, columns=["档位", "数据类别", "字段名", "类型/格式", "口径与取值说明",
                                        "必需性", "能回答什么"]).to_excel(
            xw, sheet_name="20_数据需求字段清单", index=False)
        pd.DataFrame(req_notes, columns=["档位", "数据类别", "口径陷阱", "拿到后可做"]).to_excel(
            xw, sheet_name="21_数据需求口径说明", index=False)
        # 22 指标计算公式清单（2026-11-20 新增，与报告19.9共用同一份数据）
        f_rows = []
        for name, formula, nature, desc in METRIC_FORMULAS:
            if formula is None:
                f_rows.append([name, "（分类）", "", ""])
            else:
                f_rows.append([name, formula, nature, _strip(desc)])
        pd.DataFrame(f_rows, columns=["类别/指标", "计算公式", "性质", "说明"]).to_excel(
            xw, sheet_name="22_指标计算公式", index=False)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--platform", default=None, help="平台运行表路径（显式指定时优先）")
    ap.add_argument("--data-dir", default=None, help="本期数据目录（自动发现平台/主表/周/分车型）")
    ap.add_argument("--period", default=None, help="期号 YYYYMM，配合内置 数据/YYYYMM 目录")
    ap.add_argument("--outdir", default=None)
    a = ap.parse_args()

    # 统一路径上下文：--data-dir / --period 优先，否则退回原 202610 默认
    ctx = None
    if a.data_dir or a.period:
        import data_context as DC
        ctx = (DC.DataContext.from_dir(a.data_dir, a.period)
               if a.data_dir else DC.DataContext.from_period(a.period))
        DC.configure_claims(ctx)
        ctx.require("platform")
        platform_path = a.platform or ctx.platform
        outdir = a.outdir or os.path.join(K.ROOT, "output", f"理赔专项分析_{ctx.period}")
    else:
        platform_path = a.platform or K._find(K.DEFAULT_BASE, "*平台运行情况*.xlsx")
        outdir = a.outdir or os.path.join(K.ROOT, "output", "理赔专项分析_202610")
    os.makedirs(outdir, exist_ok=True)
    data = K.load(platform_path)
    R = build_model(data)
    html_path = os.path.join(outdir, "车险理赔专项分析报告.html")
    xlsx_path = os.path.join(outdir, "车险理赔专项分析明细.xlsx")
    claims, _ = D.peer_claims(data=data)
    comb = D.combined_claims(claims)
    segdec = D.segment_decomposition(D.segment_weights(), D.baseline_rates(data))
    R["drivers"] = {
        "main": D.main_structure(), "fuel": D.fuel_structure(), "week": D.week_structure(),
        "cartype": D.cartype_structure(), "claims": claims,
        "combined": comb, "segments": segdec,
        "verify": D.verify_judgment(claims, comb, segdec, data),
        "split": RS.split(platform_path),
        "data_needs": RS.DATA_NEEDS,
        "coverage": CA.audit(),
        "caliber": CC.caliber_check(),
    }
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(render(R))
    mobile_path = os.path.join(outdir, "车险理赔专项分析报告_手机版.html")
    with open(mobile_path, "w", encoding="utf-8") as f:
        f.write(render_mobile(R))
    to_excel(R, xlsx_path)
    print("完成：")
    print("  HTML:", html_path)
    print("  手机版:", mobile_path)
    print("  Excel:", xlsx_path)
    t = R["total"]
    print(f"  综合：出险率 {_p(t['me']['出险率'])} vs {_p(t['market']['出险率'])}，"
          f"简单赔付率 {_p(t['me']['简单赔付率'])} vs {_p(t['market']['简单赔付率'])}，"
          f"满期赔付率 {_p(t['me']['满期赔付率'])} vs {_p(t['market']['满期赔付率'])}")


if __name__ == "__main__":
    main()
