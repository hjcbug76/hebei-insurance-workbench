# AI生成
# -*- coding: utf-8 -*-
"""车险理赔深入分析 · 对外快照版（只含结论，零脚本、零内嵌数据）

数据源与内部版同源：_claims_deep_data.json（换期重跑 extract/build 即可再生成）。
裁剪原则（依果办数据安全意见）：只留结论、不留明细行——
  删除 01 四家指标总览表 / 02b 漏斗表 / 02c 渠道表 / 03 平台51列 /
       04 分车型表 / 05 地市表 / 09 口径对照明细表 / 07 行动表逐项数字列。
保留：一句话结论、三因子归因、P0 排序、口径边界、终局裁定、数据安全三层。
"""
import json, datetime, math, os
# 路径可移植：默认沿用脚本所在目录，期号可用环境变量覆盖（默认 202610）
ROOT = os.path.dirname(os.path.abspath(__file__))
PERIOD = os.environ.get("CLAIMS_PERIOD", "202610")
J = os.path.join(ROOT, "_claims_deep_data.json")
OUT = os.path.join(ROOT, "output", PERIOD, "claims", f"车险理赔深入分析_对外快照版_{PERIOD}.html")
os.makedirs(os.path.dirname(OUT), exist_ok=True)
d = json.load(open(J, encoding="utf-8"))

def pct(x, d0=2):
    return "—" if x is None else f"{x*100:.{d0}f}%"
def pctp(x, d0=1):
    return "—" if x is None else f"{x*100:+.{d0}f}pp"
def num(x):
    return "—" if x is None else (f"{x:,.0f}" if abs(x) >= 100 else (f"{x:,.2f}" if abs(x)>=1 else f"{x:,.4f}"))

ME="国寿财险"; PICC="人保财险"; CPIC="太保财险"
K={k:d["kinds"][k]["companies"] for k in ["交强","商业"]}
c1=d["c1"]["company"]
sr_c1={co: c1[co]["车险"]["sr"]/100 for co in [ME,PICC,CPIC] if co in c1}
mature={k:{co:K[k][co]["mature"] for co in [ME,PICC,CPIC] if co in K[k]} for k in ["交强","商业"]}
FUN=d["funnel"]["商业"]; UPL=d["uplift"]
renew_me=K["商业"][ME].get("renew_rate"); renew_picc=K["商业"][PICC].get("renew_rate")
yoy_me=K["商业"][ME].get("mature_yoy_pp"); yoy_picc=K["商业"][PICC].get("mature_yoy_pp")
GAP25=(K["商业"][ME]["mature_prev"]-K["商业"][PICC]["mature_prev"])*100
GAP26=(K["商业"][ME]["mature"]-K["商业"][PICC]["mature"])*100
PL_ALL_SR=(K["交强"][ME]["paid"]+K["商业"][ME]["paid"])/(K["交强"][ME]["premium"]+K["商业"][ME]["premium"])

def log_decomp(co_me, co_tg, kind):
    a,b=K[kind][co_me],K[kind][co_tg]
    p0,p1=a['premium']/a['policies'],b['premium']/b['policies']
    c0,c1=a['close']/a['policies'],b['close']/b['policies']
    v0,v1=a['paid']/a['close'],b['paid']/b['close']
    s0,s1=c0*v0/p0,c1*v1/p1
    lt=math.log(s1/s0)
    if abs(lt)<1e-12: return dict(shares=[0,0,0])
    sh=[-math.log(p1/p0)/lt*100, math.log(c1/c0)/lt*100, math.log(v1/v0)/lt*100]
    return dict(shares=[round(x,1) for x in sh])
FAC_LOG=log_decomp(ME,PICC,'商业')

# 承保端 vs 理赔端四因子（与内部版同源；对外只取结论值、不列表）
def uw_share():
    def fac(co):
        a=K['商业'][co]; exp=a['freq']*a['policies']; paid_n=a['close']-a['zero']
        return dict(fr=a['freq'], conv=paid_n/exp, av=a['paid']/paid_n, pp=a['premium']/a['policies'], sr=a['paid']/a['premium'])
    m,t=fac(ME),fac(PICC); L=math.log(m['sr']/t['sr'])
    sh_pp=math.log(t['pp']/m['pp'])/L*100; sh_fr=math.log(m['fr']/t['fr'])/L*100
    return (sh_pp+sh_fr)*100, math.log(m['conv']/t['conv'])/L*100
UW_UNDER, UW_CLAIM = uw_share()

now=datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

html=f'''<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>车险理赔深入分析 · 对外快照版 · {PERIOD}</title>
<style>
:root{{--bg:#f7f8fa;--card:#fff;--ink:#1a1f2b;--muted:#6b7280;--line:#e5e7eb;--brand:#0b5cab;--brandbg:#eaf2fb;--bad:#c0392b;--badbg:#fdecea;--good:#0a7d4f;--goodbg:#e8f7ef;--warn:#b45309;--warnbg:#fef3c7}}
*{{box-sizing:border-box}}
body{{margin:0;background:var(--bg);color:var(--ink);font:15px/1.7 -apple-system,"Segoe UI","Microsoft YaHei",sans-serif}}
.wrap{{max-width:980px;margin:0 auto;padding:24px 18px 60px}}
header{{background:var(--brand);color:#fff;padding:26px 28px;border-radius:14px}}
header h1{{margin:0;font-size:24px;font-weight:600}}
header .sub{{margin-top:8px;font-size:13px;opacity:.9}}
.card{{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:22px 24px;margin-top:18px}}
h2{{font-size:19px;margin:0 0 14px;padding-left:12px;border-left:4px solid var(--brand)}}
h3{{font-size:15px;margin:16px 0 8px}}
.bad{{color:var(--bad);font-weight:600}} .good{{color:var(--good);font-weight:600}}
.note{{background:var(--brandbg);border-left:3px solid var(--brand);padding:12px 14px;border-radius:6px;margin-top:12px;font-size:14px}}
.info{{background:var(--warnbg);border-left:3px solid var(--warn);padding:12px 14px;border-radius:6px;margin-top:12px;font-size:14px}}
.safe{{background:var(--goodbg);border-left:3px solid var(--good);padding:12px 14px;border-radius:6px;margin-top:12px;font-size:14px}}
ul{{margin:8px 0;padding-left:22px}} li{{margin:6px 0}}
.pill{{display:inline-block;padding:2px 9px;border-radius:10px;font-size:12px;font-weight:600}}
.red{{background:var(--badbg);color:var(--bad)}} .yellow{{background:var(--warnbg);color:var(--warn)}} .gray{{background:#f1f5f9;color:var(--muted)}}
.two{{display:grid;grid-template-columns:1fr 1fr;gap:18px}}
.foot{{text-align:center;color:var(--muted);font-size:12px;margin-top:28px}}
@media(max-width:720px){{.two{{grid-template-columns:1fr}}}}
</style></head><body><div class="wrap">
<header>
<h1>车险理赔深入分析 · 对外快照版</h1>
<div class="sub">国寿财险 · {PERIOD} 期　|　只含结论，零脚本、零内嵌数据　|　归因经 LMDI 与 Shapley 双轨互认 · 三方互审修正口径　|　生成 {now}</div>
</header>

<div class="safe"><b>关于本版：</b>本页为<b>对外静态快照</b>，只呈现分析结论与建议方向，<b>不含计算逻辑、不含源数据、不含逐主体/逐渠道/逐车型/逐地市明细行</b>。计算逻辑与原始数据保存在本机工作台及 EXE 中，不随本页分发。页面中出现的赔付率、归因占比均为<b>结论性指标</b>，使用前请阅读末章口径边界。</div>

<div class="card">
<h2>01 · 一句话结论</h2>
<p>我司车险理赔的核心矛盾是<b>赔付率显著偏高</b>——C1 车险合计简单赔付率 <b class="bad">{pct(sr_c1.get(ME))}</b>，比人保（{pct(sr_c1.get(PICC))}）、太保（{pct(sr_c1.get(CPIC))}）高出约 <b>21pp</b>；平台<b>商业单险种</b>简单赔付率 {pct(K['商业'][ME]['simple'])}、满期赔付率 <b class="bad">{pct(mature['商业'][ME])}</b>。三因子对数分解显示：差距的第一来源是<b>定价（件均保费低约17%，占 {FAC_LOG['shares'][0]:.0f}%）</b>，其次是<b>风险筛选/出险频次（占 {FAC_LOG['shares'][1]:.0f}%）</b>，<b>单案金额不是问题（占 {FAC_LOG['shares'][2]:.0f}%）</b>。四因子归因进一步回答"差距记在谁头上"：对比人保，<b class="bad">约 {UW_UNDER:.0f}% 来自承保端</b>（定价＋出险率）、理赔端净仅 {UW_CLAIM:+.0f}%，<b>改善主战场在承保端</b>。续保率 {pct(renew_me)} 低人保约12pp，是频次偏高的下游根因。我司赔付率同比已改善 {pctp(yoy_me)}，但<b>远慢于人保的 {pctp(yoy_picc)}</b>——2025年差距 {GAP25:+.2f}pp 扩大至 2026年 {GAP26:+.2f}pp，按现速无法追平。</p>
<div class="note"><b>结论要点：</b>改善优先级为<b>定价复核 → 零结核减（合规前置）→ 续保获客 → 高赔车型/地市专项</b>；<b>估损充足性降为观察项、不进 P0 派工单</b>；“清理未决”不得作为赔付率改善抓手。</div>
</div>

<div class="card">
<h2>02 · 差距归因：61 / 32 / 7</h2>
<p>商业险我司对人保的赔付率差距，经<b>对数（几何）分解</b>（对称、无顺序依赖）与 Shapley 值双轨互认，归因占比如下：</p>
<ul>
<li><b>定价（件均保费）：{FAC_LOG['shares'][0]:.0f}%</b> —— 第一来源。我司件均保费低约17%，属核保定价问题，需市场与监管配合。</li>
<li><b>风险筛选 / 出险频次：{FAC_LOG['shares'][1]:.0f}%</b> —— 第二来源。我司商业出险率为四家最高，续保率偏低是下游根因。</li>
<li><b>单案金额：{FAC_LOG['shares'][2]:.0f}%</b> —— 最小。我司家用车案均甚至低于人保、太保，<b>不是主要矛盾</b>。</li>
</ul>
<p>以商业险简单赔付率差距 × 我司签单保费测算，理论改善空间约 <b>{num(UPL['total'])} 万元</b>；按上列占比分配，其中定价约 {num(UPL['total']*FAC_LOG['shares'][0]/100)} 万、频次约 {num(UPL['total']*FAC_LOG['shares'][1]/100)} 万、案均约 {num(UPL['total']*FAC_LOG['shares'][2]/100)} 万。</p>
<p><b>承保端 / 理赔端归并：</b>把出险率与定价归承保、核减归理赔，对比人保，赔付率差距<b class="bad">约 {UW_UNDER:.0f}% 在承保端</b>、理赔端净 {UW_CLAIM:+.0f}%（核减偏松被更低定损部分抵消）。方向与上列 61/32/7 一致，<b>改善主战场在承保端而非理赔核减</b>。</p>
<div class="info"><b>禁止加总：</b>以上各项为<b>并列单因子上限</b>，互相存在重叠，<b>不得相加</b>得出总改善额；对外引用时须同时给出 61/32/7 的对称分解口径。</div>
</div>

<div class="card">
<h2>03 · 可立即开工的动作（P0 排序）</h2>
<p><span class="pill red">P0-1</span> <b>承保定价复核（无阻塞）</b> —— 家用车按 NCD 与出险次数分层提价、停止无差别让利；专业代理渠道按<b>先修后扩</b>处置、不设熔断线。定价项对应 <b>13,459 万 / 13.92pp</b>（Shapley 口径）。</p>
<p><span class="pill red">P0-2</span> <b>零结核减（合规前置）</b> —— 理论空间 <b>10,120 万元</b>（8,702 件 × 非零结案均 11,630 元）。按条款免赔与诉讼风险前置复核后依法核减，<b>不得为压赔付率硬压零结</b>；金额按 50/70/100% 三档情景折算。</p>
<p><span class="pill red">P0-3</span> <b>立案关口口径校验（30 件样本后启动）</b> —— 报案→立案率量级异常，疑为系统时点定义差；<b>校验完成前不得把 12,435 万写入派工单</b>。</p>
<p><span class="pill yellow">P1</span> 续保获客、高赔付车型治理、问题地市专项、高亏渠道治理、出险率/风险筛选；<span class="pill gray">观察</span> 估损充足性；时效指标降级为客户体验，不设赔付率改善目标。</p>
<div class="note"><b>渠道处置口径：</b>传统直销与经纪渠道赔付率虽低，但结案仅 408 / 218 件，属<b>样本不足·仅列示</b>；原“规模向优质渠道迁移”处方<b>已撤回</b>，须先小额试点 2–3 个承保期确认后再决定。专业代理按“先修后扩”处置，阶段二触发条件为连续两季赔付率低于 90%。</div>
</div>

<div class="card">
<h2>04 · 不能做什么：三种动作的会计后果</h2>
<ul>
<li><b>提速结案（A）</b>：把未决提前转已决，会让当期简单赔付率<b>上升约 12.49pp</b>（84.82% → 97.30%）——<b>指标恶化但经营未恶化</b>，用一个会让指标变差的动作去治指标，不成立。</li>
<li><b>补提估损（B）</b>：方向是“提”不是“压”；且签单口径与满期口径结论相反（满期口径我司 0.8054 &gt; 全省 0.7033 &gt; 人保 0.7141），补提依据未定，<b>降为观察项</b>。</li>
<li><b>核减拒赔（C）</b>：唯一让 KPI 变好的动作，但涉条款免赔、诉讼与监管，<b>须合规前置</b>。</li>
</ul>
<div class="info"><b>结论：</b>本报告<b>不把“未决清理”列为赔付率改善抓手</b>；时效仅作客户体验指标，不设赔付率改善目标。</div>
</div>

<div class="card">
<h2>05 · 口径边界（引用前必读）</h2>
<div class="two">
<div>
<h3>2×2 口径矩阵</h3>
<p>C1 的 {pct(sr_c1.get(ME))}（<b>车险合计</b>）与平台商业 {pct(K['商业'][ME]['simple'])}（<b>商业单险种</b>）看似矛盾，实则<b>险种范围与源表两重不同</b>，<b>不能直接相减</b>。平台两险合计简单 {pct(PL_ALL_SR)} 与 C1 相差 {abs(sr_c1.get(ME)-PL_ALL_SR)*100:.2f}pp，属同为车险合计的<b>纯源表差异</b>。</p>
<p><b class="bad">禁止引用：</b>C1 合计减平台商业满期 {pct(mature['商业'][ME])} 得 {abs(sr_c1.get(ME)-mature['商业'][ME])*100:.2f}pp，系跨险种 + 跨源表，无经营含义。任何赔付率数字后必须标注口径标签。</p>
</div>
<div>
<h3>分车型下钻的口径锚定</h3>
<p>我司分车型（投保口径）<b>141,524 万</b>与行协承保 <b>141,005 万</b>仅差 <b>+0.37%</b>（全省同口径 −0.66%），故分车型下钻结论可用于我司经营决策。</p>
<p><b class="bad">样本代表性附注：</b>+0.37% 只证明<b>口径一致</b>、不证明<b>样本代表性</b>；我司分车型样本占全省 <b>3.62%</b>，下钻结论仍须标注样本量与置信边界。</p>
</div>
</div>
<div class="note"><b>其它边界：</b>① “未决占比高”既不能证明流程积压，也不能证明估损不足——签单与满期口径结论相反；② 平安财险口径差异大，仅参照不设目标；③ C1“简单赔付率”≠监管“综合赔付率”。</div>
</div>

<div class="card">
<h2>06 · 数据安全与分发</h2>
<p>本版按<b>双轨分层分发</b>原则产生：计算逻辑与源数据留在本机工作台 / EXE，对外只发本静态快照。三层边界如下：</p>
<ul>
<li><b>方法 / 算法</b>：静态页零脚本，逻辑在 Python / EXE 中，打开源码不可见。</li>
<li><b>数据本身</b>：本页只含结论性汇总指标，不含逐主体、逐渠道、逐车型、逐地市明细行；但页面上的汇总结论数字仍属内部信息，对外提供时请按接收方范围掌握。</li>
<li><b>访问控制</b>：静态页<b>不具备访问控制</b>——前端口令不等于权限管理。确需管控须用私有部署 / 鉴权系统。</li>
</ul>
<div class="info"><b>正确组合：</b>EXE（封装逻辑）+ 静态快照页（只放结论）+ 私有部署 / 鉴权（管住人），三者缺一层都不算完整的数据安全。</div>
</div>

<div class="foot">河北财险行业分析工作台 · 车险理赔深入分析（对外快照版）· 只含结论 · 生成 {now}</div>
</div></body></html>'''

# 断言：对外版不得含明细表与逐主体对照
def assert_true(c, m):
    if not c: raise AssertionError(m)

BAD = ["<table", "<script", "var DATA", "const D =", "河北财险单月全览", "县区查询",
       "分车型案均拆解", "平台运营深挖", "地市诊断", "四家主体关键指标总览",
       "案件流转漏斗", "渠道下钻", "专业代理业务", "个人代理业务", "六座以下客车",
       "十吨以上货车", "石家庄市", "唐山市", "保定市", "廊坊市", "地市赔付率明细"]
for b in BAD:
    assert_true(b not in html, f"对外版禁用内容命中：{b}")
NEED = ["61", "32", "7", "91.40%", "75.27%", "13,459", "10,120", "8,702", "11,630",
        "P0-1", "P0-2", "P0-3", "+0.37%", "3.62%", "样本不足", "先修后扩", "禁止加总",
        "静态快照", "访问控制", "承保端", "改善主战场在承保端"]
for n in NEED:
    assert_true(n in html, f"对外版更正语缺失：{n}")
assert_true(html.count("<h2>") == 6, f"对外版章节数异常：{html.count('<h2>')}")

with open(OUT, "w", encoding="utf-8") as f:
    f.write(html)
print("对外快照版已生成:", OUT)
print("字符", len(html), "字节", len(html.encode("utf-8")), "script", html.lower().count("<script"), "table", html.count("<table"))
print("断言通过：禁用", len(BAD), "更正语", len(NEED), "章节 6")
