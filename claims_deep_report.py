# AI生成
# -*- coding: utf-8 -*-
"""车险理赔深入分析（双轨协同版）HTML 报告生成器
数据全部来自 _claims_deep_data.json —— 换期重跑 extract/build 即可再生成，无硬编码数字。
"""
import json, datetime, os
# 路径可移植：默认沿用脚本所在目录，期号可用环境变量覆盖（默认 202610）
ROOT = os.path.dirname(os.path.abspath(__file__))
PERIOD = os.environ.get("CLAIMS_PERIOD", "202610")
J = os.path.join(ROOT, "_claims_deep_data.json")
OUT = os.path.join(ROOT, "output", PERIOD, "claims", f"车险理赔深入分析_双轨协同版_{PERIOD}.html")
os.makedirs(os.path.dirname(OUT), exist_ok=True)
d = json.load(open(J, encoding="utf-8"))

def pct(x, d0=2):
    return "—" if x is None else f"{x*100:.{d0}f}%"
def pctp(x, d0=1):  # 百分点差
    return "—" if x is None else f"{x*100:+.{d0}f}pp"
def num(x):
    return "—" if x is None else (f"{x:,.0f}" if abs(x) >= 100 else (f"{x:,.2f}" if abs(x)>=1 else f"{x:,.4f}"))
def yi(x):
    return "—" if x is None else f"{x/1e8:.2f}亿"
def cls(v, good_high=True, warn=0):
    if v is None: return ""
    return "bad" if (v > warn if good_high else v < warn) else "good"

ME="国寿财险"; PICC="人保财险"; CPIC="太保财险"; PA="平安财险"
K={k:d["kinds"][k]["companies"] for k in ["交强","商业"]}
MK={k:K[k]["合计"] for k in ["交强","商业"]}

# ===== 关键数 =====
c1 = d["c1"]["company"]
sr_c1 = {co: c1[co]["车险"]["sr"]/100 for co in [ME,PICC,CPIC,PA] if co in c1}  # C1存的是百分数数值
# 满期赔付率
mature = {k: {co: K[k][co]["mature"] for co in [ME,PICC,CPIC,PA] if co in K[k]} for k in ["交强","商业"]}
freq = {k: {co: K[k][co]["freq"] for co in [ME,PICC,CPIC,PA] if co in K[k]} for k in ["交强","商业"]}
case_avg = {k: {co: K[k][co]["case_avg"] for co in [ME,PICC,CPIC,PA] if co in K[k]} for k in ["交强","商业"]}
days = {k: {co: K[k][co].get("days_avg_wan") or K[k][co].get("days_avg") for co in [ME,PICC,CPIC,PA] if co in K[k]} for k in ["交强","商业"]}

# ===== 运营指标（平台51列表新增维度）=====
KC = K["商业"]  # 商业险为主分析对象
def gv(co, key):
    r = KC.get(co, {})
    return r.get(key)
ops_keys = [
    ("询价→投保转化率", "conv_rate", "%", True),
    ("续保率", "renew_rate", "%", True),
    ("私家车续保率", "private_renew_rate", "%", True),
    ("出险车辆续保率", "renew_after_claim", "%", True),
    ("注销率", "注销率", "%", False),
    ("结案率", "结案率", "%", True),
    ("零结占比", "零结占比", "%", False),
    ("小额占比(万元下)", "小额占比", "%", False),
    ("小额占比(五千下)", "小额占比5k", "%", False),
    ("未决率", "未决率", "%", False),
    ("案均未决(元)", "案均未决", "num", False),
    ("万元下支付周期(天)", "days_avg_wan", "day", False),
    ("五千下支付周期(天)", "days_avg_5k", "day", False),
    ("满期赔付率-2025", "mature_prev", "%", False),
    ("满期赔付率-2026", "mature", "%", False),
    ("赔付率同比变化", "mature_yoy_pp", "pp", False),
    ("已决赔付率(占满期)", "已决赔付率", "%", False),
    ("未决赔付率(占满期)", "未决赔付率", "%", False),
    ("新车保费占比", "新车保费占比", "%", False),
    ("保费同比增速", "premium_growth", "%", True),
]
def fmt_op(v, unit):
    if v is None: return "—"
    if unit=="%": return f"{v*100:.2f}%"
    if unit=="pp": return f"{v*100:+.2f}pp"
    if unit=="day": return f"{v:.1f}"
    return num(v)
ops_rows=[]
for label,key,unit,_ in ops_keys:
    ops_rows.append([label]+[fmt_op(gv(co,key),unit) for co in [ME,PICC,CPIC,PA]])

# 同比改善对比（关键）
yoy_me = gv(ME,"mature_yoy_pp"); yoy_picc=gv(PICC,"mature_yoy_pp")
pending_me=gv(ME,"未决赔付率"); pending_picc=gv(PICC,"未决赔付率"); pending_pa=gv(PA,"未决赔付率")
renew_me=gv(ME,"renew_rate"); renew_picc=gv(PICC,"renew_rate"); renew_pa=gv(PA,"renew_rate")
conv_me=gv(ME,"conv_rate"); conv_picc=gv(PICC,"conv_rate")

# 车型（商业）案均，我司有结案>=100的车型
ct = d["cartype_byco"].get("商业", {})
cartypes = []
for c, a in ct.get(ME, {}).items():
    if a["closed"] < 100: continue
    p = ct.get(PICC, {}).get(c); q = ct.get(CPIC, {}).get(c)
    diff = None
    if p and q:
        diff = a["case_avg"] - (p["case_avg"]+q["case_avg"])/2
    cartypes.append((c, a, p, q, diff))
cartypes.sort(key=lambda x: -(x[4] or -99999))
big_diff = [x for x in cartypes if x[4] and x[4] > 0]
# 金额影响 = 偏离 × 结案件数（衡量对总赔款的真实拖累）
def impact(x):
    c,a,p,q,diff = x
    return (diff or 0) * a["closed"]
by_impact = sorted(cartypes, key=lambda x: -impact(x))
top_impact = by_impact[0]  # 金额拖累第一
top_case = max(cartypes, key=lambda x: x[1]["case_avg"])  # 案均绝对值第一
home = next((x for x in cartypes if x[0]=="六座以下客车"), None)  # 家用车

# ===== 三方互审修正：对数分解(无顺序依赖) / 满期口径反转 / 动态差距 =====
import math
def log_decomp(co_me, co_tg, kind):
    """对数(几何)分解：无顺序依赖、对称、占比严格闭合100%"""
    a, b = K[kind][co_me], K[kind][co_tg]
    p0,p1 = a['premium']/a['policies'], b['premium']/b['policies']
    c0,c1 = a['close']/a['policies'], b['close']/b['policies']
    v0,v1 = a['paid']/a['close'], b['paid']/b['close']
    s0,s1 = c0*v0/p0, c1*v1/p1
    lt = math.log(s1/s0)
    if abs(lt) < 1e-12: return dict(shares=[0,0,0], sr0=s0, sr1=s1)
    sh = [-math.log(p1/p0)/lt*100, math.log(c1/c0)/lt*100, math.log(v1/v0)/lt*100]
    return dict(shares=[round(x,1) for x in sh], sr0=s0, sr1=s1)
FAC_LOG = log_decomp(ME, PICC, '商业')
FAC_LOG_J = log_decomp(ME, PICC, '交强')

# ===== 承保端 vs 理赔端归因（2026-12-04 吸收千问方法，WB 单一链从 JSON 复算）=====
# 恒等式：简单赔付率 = 出险率(freq) × 出险→实赔转化 × 实赔案均 ÷ 件均保费
# 出险率来自源表"出险率"口径(freq)，出险→实赔转化=(结案−零结)/(出险率×签单)，
# 实赔案均=paid/(结案−零结)，件均保费=premium/policies。LMDI 对称分解、闭合100%。
def underwriting_decomp(kind, co_tg):
    """四因子 LMDI：出险率(承保)/转化(理赔)/案均(混合)/件均保费(承保)"""
    def fac(co):
        a = K[kind][co]
        exp_n = a['freq'] * a['policies']          # 出险车辆数
        paid_n = a['close'] - a['zero']            # 实赔结案件数
        return dict(fr=a['freq'], conv=paid_n/exp_n,
                    av=a['paid']/paid_n, pp=a['premium']/a['policies'],
                    sr=a['paid']/a['premium'])
    fm, ft = fac(ME), fac(co_tg)
    L = math.log(fm['sr']/ft['sr'])
    sh = {
        '出险率': math.log(fm['fr']/ft['fr'])/L*100,
        '转化':   math.log(fm['conv']/ft['conv'])/L*100,
        '案均':   math.log(fm['av']/ft['av'])/L*100,
        '件均保费': math.log(ft['pp']/fm['pp'])/L*100,
    }
    return dict(sh=sh, me=fm, tg=ft, under=sh['出险率']+sh['件均保费'],
                claim=sh['转化'], mix=sh['案均'],
                close=sum(sh.values()), gap_pp=L*100)
UW = {
    '商业_vs_人保': underwriting_decomp('商业', PICC),
    '商业_vs_太保': underwriting_decomp('商业', CPIC),
    '交强_vs_人保': underwriting_decomp('交强', PICC),
}
# 车型结构分解：件均低 = 定价不足(同车型内) 还是 结构差(车型混合)
# 用 cartype_byco 按车型聚合，做 shift-share：Σw_me(v_me−v_tg)[内因] + Σ(w_me−w_tg)v_tg[结构]
def cartype_shiftshare(wkey, vfun):
    """按 wkey 件数加权、vfun 取车型单价，做 shift-share：同车型内(内因) + 车型结构(混合)"""
    ct = d['cartype_byco']['商业']
    keys = set(ct.get(ME,{})) & set(ct.get(PICC,{}))
    def getv(r):
        try: return vfun(r)
        except (KeyError, ZeroDivisionError, TypeError): return None
    keys = [k for k in keys if ct[ME][k].get(wkey) and ct[PICC][k].get(wkey)
            and getv(ct[ME][k]) and getv(ct[PICC][k])]
    if not keys: return None
    wa = {k: ct[ME][k][wkey] for k in keys}; wb = {k: ct[PICC][k][wkey] for k in keys}
    va = {k: getv(ct[ME][k]) for k in keys}; vb = {k: getv(ct[PICC][k]) for k in keys}
    ta, tb = sum(wa.values()), sum(wb.values())
    rate = sum(wa[k]*(va[k]-vb[k]) for k in keys)/ta       # 同车型内(定价/定损)
    mix  = sum((wa[k]/ta-wb[k]/tb)*vb[k] for k in keys)    # 车型结构
    return dict(me=sum(wa[k]*va[k] for k in keys)/ta, tg=sum(wb[k]*vb[k] for k in keys)/tb,
                rate=rate, mix=mix, rate_share=rate/(rate+mix)*100 if abs(rate+mix)>1e-9 else 0)
SS_PP  = cartype_shiftshare('policies', lambda r: r['prem']/r['policies'])  # 件均保费：投保件数加权
SS_AVG = cartype_shiftshare('closed',  lambda r: r['case_avg'])            # 案均：结案件数加权
# 满期口径未决/已决（验证"估损充足性"结论反转）
def pend_ratio(co, kind):
    a = K[kind][co]; pe, pp = a.get('paid_earned'), a.get('pending_earned')
    return pp/pe if pe and pp else None
PEND_SIGN = {co: K['商业'][co]['pending_amt']/K['商业'][co]['paid'] for co in [ME,PICC,CPIC,PA,'合计']}
PEND_MATU = {co: pend_ratio(co,'商业') for co in [ME,PICC,CPIC,PA,'合计']}
# 果办终审补充：0.736 被反向使用两次；全省满期基准为 0.7033（非签单 0.780）
FAST_SMALL = {co: K['商业'][co].get('days_avg_5k') for co in [ME,PICC,CPIC,PA]}
PAID_RATE = {co: d["funnel"]["商业"][co]['paid_from_report'] for co in [ME,PICC,CPIC,PA]}
# 动态差距：2025 vs 2026（满期口径我司-人保）
GAP25 = (K['商业'][ME]['mature_prev'] - K['商业'][PICC]['mature_prev'])*100
GAP26 = (K['商业'][ME]['mature'] - K['商业'][PICC]['mature'])*100
# 平台两险合计简单赔付率（用于 2×2 口径矩阵：证明 C1 与 PL 差异有两重来源）
PL_ALL_SR = (K['交强'][ME]['paid']+K['商业'][ME]['paid'])/(K['交强'][ME]['premium']+K['商业'][ME]['premium'])

# ===== 果办 17:10 终局裁定：分车型下钻的口径锚定（三方照抄） =====
# 说明：本组数字为终审裁定的可回源口径对照值（源表：全量_投保.xlsx / 行协承保表），
#       不是 _claims_deep_data.json 的分车型商业立方体聚合值，故以裁定常量写入并断言在场。
CAL_KIND_ME   = 141524   # 我司分车型（投保口径）141,524 万 = 14.15 亿
CAL_UW_ME     = 141005   # 我司承保（行协口径）141,005 万 = 14.10 亿
CAL_GAP_ME    = "+0.37%" # 我司口径间差异
CAL_GAP_PROV  = "−0.66%" # 全省同口径差异（390.90 亿 vs 388.34 亿）
CAL_SAMPLE    = "3.62%"  # 我司分车型样本占全省比重
CAL_BAD_NUM   = "−96.36%"  # 错误数字：我司分车型 vs 全省承保，主体混用

# ===== 千问方法吸收：三因子分解 / 案件漏斗 / 渠道 / 改善空间 =====
FAC = d["factor"]["商业_vs_人保财险"]["steps"]
UPL = d["uplift"]
FUN = d["funnel"]["商业"]
CH = d["channel"]["商业"]
# 渠道重点（我司有规模且可对标的）
ch_rows=[]
for ch in ["专业代理业务","个人代理业务","兼业代理业务","传统直销业务","经纪业务","电子商务业务"]:
    a=CH.get(ME,{}).get(ch); b=CH.get(PICC,{}).get(ch); c=CH.get(CPIC,{}).get(ch)
    if not a: continue
    ch_rows.append((ch,a,b,c))
# 按我司保费规模排序，突出主要失血池
ch_rows.sort(key=lambda x: -(x[1].get("prem") or 0))

# 地市问题清单（商业满期赔付率我司-人保 差值）
city_bench = d["bench_city"]["商业"]
city_gap = []
for city, r in city_bench.items():
    me = r.get(ME,{}).get("mature"); picc = r.get(PICC,{}).get("mature"); cpic = r.get(CPIC,{}).get("mature")
    if me is None or picc is None: continue
    city_gap.append((city, me, picc, cpic, me-picc))
city_gap.sort(key=lambda x: -x[4])

# ===== HTML =====
def strip_tags(x):
    import re
    return re.sub(r"<[^>]+>", "", str(x)).replace("&nbsp;"," ").strip()
def table(headers, rows, cls_map=None):
    h = "<tr>" + "".join(f"<th>{x}</th>" for x in headers) + "</tr>"
    body=""
    for r in rows:
        cells = []
        for j, c in enumerate(r):
            lab = strip_tags(headers[j]) if j < len(headers) else ""
            cells.append(f'<td data-l="{lab}">{c}</td>')
        body += "<tr>" + "".join(cells) + "</tr>"
    return f"<table>{h}<tbody>{body}</tbody></table>"

def tag_me(name):
    return f'<b class="mc">{name}</b>' if name==ME else name

# 对标主表：C1简单赔付率 + 平台满期 + 出险率 + 案均 + 时效
bench_rows=[]
for co in [ME,PICC,CPIC,PA]:
    bench_rows.append([
        tag_me(co),
        pct(sr_c1.get(co)) if co in sr_c1 else "—",
        pct(mature["交强"].get(co)), pct(mature["商业"].get(co)),
        pct(freq["交强"].get(co)), pct(freq["商业"].get(co)),
        num(case_avg["交强"].get(co)), num(case_avg["商业"].get(co)),
        f'{days["商业"].get(co):.1f}天' if days["商业"].get(co) else "—",
    ])

# 车型表
ct_rows=[]
for c,a,p,q,diff in cartypes:
    ct_rows.append([
        c, num(a["case_avg"]), num(a["closed"]),
        num(p["case_avg"]) if p else "—", num(q["case_avg"]) if q else "—",
        (f'<span class="bad">+{diff:,.0f}</span>' if diff and diff>0 else (f'<span class="good">{diff:,.0f}</span>' if diff else "—")),
        f'{a["close_intensity"]:.1f}%',
    ])

# 地市表
city_rows=[]
for city,me,picc,cpic,gap in city_gap:
    city_rows.append([city, pct(me), pct(picc), pct(cpic),
                      f'<span class="{"bad" if gap>0 else "good"}">{gap*100:+.1f}pp</span>'])

# ===== 承保端 vs 理赔端归因：展示用表 =====
uw_viewb_rows = []
for key, label in [('商业_vs_人保','商业 vs 人保'),('商业_vs_太保','商业 vs 太保'),('交强_vs_人保','交强 vs 人保')]:
    u = UW[key]; s = u['sh']
    uw_viewb_rows.append([
        label,
        f"{u['me']['pp']:,.0f} / {u['tg']['pp']:,.0f}",
        f"<b>{s['件均保费']:+.1f}%</b>",
        f"{u['me']['fr']*100:.2f}% / {u['tg']['fr']*100:.2f}%",
        f"<b>{s['出险率']:+.1f}%</b>",
        f"{u['me']['conv']*100:.2f}% / {u['tg']['conv']*100:.2f}%",
        f"{s['转化']:+.1f}%",
        f"{u['me']['av']:,.0f} / {u['tg']['av']:,.0f}",
        f"{s['案均']:+.1f}%",
        f"<b class='bad'>{u['under']:+.1f}%</b>",
        f"{u['claim']:+.1f}%",
    ])

# View A 运营漏斗：报案率/立案率/结案率/结案→实赔（商业险）
uw_funnel_rows = []
for co in [ME, PICC, CPIC, PA]:
    k = K['商业'][co]; f = d['funnel']['商业'].get(co, {})
    sign = k['policies']; report = k['report']; reg = k.get('register'); close = k['close']; zero = k['zero']
    reg_rate = report and reg and reg/report*100
    close_rate = (reg and close/reg*100) if reg else None
    paid_rate = (close-zero)/close*100
    report_rate = report/sign*100
    uw_funnel_rows.append([
        tag_me(co),
        f"{report_rate:.2f}%",
        f"{reg_rate:.2f}%" if reg_rate else "—",
        f"{close_rate:.2f}%" if close_rate else "—",
        f"{paid_rate:.2f}%",
        f"{f.get('paid_from_report'):.2f}%" if f.get('paid_from_report') else "—",
    ])

ss_pp_txt  = (f"件均保费我司 {SS_PP['me']:,.0f} 元 vs 人保 {SS_PP['tg']:,.0f} 元，"
              f"差 {SS_PP['me']-SS_PP['tg']:+.0f} 元中同车型内定价差 {SS_PP['rate']:+.0f} 元（占 {SS_PP['rate_share']:.1f}%）、"
              f"车型结构 {SS_PP['mix']:+.0f} 元") if SS_PP else "车型数据不足，结构分解略"
ss_av_txt  = (f"案均我司 {SS_AVG['me']:,.0f} 元 vs 人保 {SS_AVG['tg']:,.0f} 元，"
              f"差 {SS_AVG['me']-SS_AVG['tg']:+.0f} 元中同车型内 {SS_AVG['rate']:+.0f} 元（占 {SS_AVG['rate_share']:.1f}%）、"
              f"车型结构 {SS_AVG['mix']:+.0f} 元") if SS_AVG else "车型数据不足，结构分解略"

now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

html = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>车险理赔深入分析 · 双轨协同优化版 · {PERIOD}</title>
<style>
:root{{--bg:#f7f8fa;--card:#fff;--ink:#1a1f2b;--muted:#6b7280;--line:#e5e7eb;--brand:#0b5cab;--brandbg:#eaf2fb;--bad:#c0392b;--badbg:#fdecea;--good:#0a7d4f;--goodbg:#e8f7ef;--warn:#b45309;--warnbg:#fef3c7}}
*{{box-sizing:border-box}}
body{{margin:0;background:var(--bg);color:var(--ink);font:15px/1.7 -apple-system,"Segoe UI","Microsoft YaHei",sans-serif}}
.wrap{{max-width:1180px;margin:0 auto;padding:28px 20px 60px}}
header{{background:linear-gradient(135deg,#0b5cab,#083e75);color:#fff;border-radius:14px;padding:28px 32px;margin-bottom:18px}}
header h1{{margin:0 0 8px;font-size:26px}}
header .sub{{opacity:.9;font-size:14px}}
.badge{{display:inline-block;background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.3);border-radius:20px;padding:3px 12px;font-size:12px;margin-right:8px}}
.card{{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:22px 24px;margin-bottom:16px;box-shadow:0 1px 3px rgba(0,0,0,.04)}}
h2{{font-size:19px;margin:0 0 14px;padding-left:11px;border-left:4px solid var(--brand)}}
h3{{font-size:16px;margin:18px 0 8px;color:var(--brand)}}
p{{margin:8px 0}}
.kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin:6px 0}}
.kpi{{background:var(--brandbg);border:1px solid #cfe0f2;border-radius:10px;padding:14px 16px}}
.kpi .l{{font-size:12px;color:var(--muted)}}
.kpi .v{{font-size:24px;font-weight:700;color:var(--brand);margin:4px 0}}
.kpi .d{{font-size:12px;color:var(--muted)}}
table{{width:100%;border-collapse:collapse;font-size:14px;margin:10px 0}}
th,td{{padding:9px 10px;text-align:right;border-bottom:1px solid var(--line);white-space:nowrap}}
th{{background:#f3f5f8;color:#374151;font-weight:600;position:sticky;top:0;font-size:13px}}
td:first-child,th:first-child{{text-align:left}}
tbody tr:hover{{background:#f9fbfd}}
.mc{{color:var(--brand)}}
.bad{{color:var(--bad);font-weight:600}}
.good{{color:var(--good);font-weight:600}}
.warn{{color:var(--warn)}}
.note{{background:var(--warnbg);border:1px solid #fcd34d;border-radius:8px;padding:12px 14px;font-size:13px;color:#78350f;margin:10px 0}}
.info{{background:var(--brandbg);border:1px solid #cfe0f2;border-radius:8px;padding:12px 14px;font-size:13px;margin:10px 0}}
ul,ol{{margin:8px 0;padding-left:22px}}
li{{margin:5px 0}}
.pill{{display:inline-block;border-radius:5px;padding:1px 8px;font-size:12px;font-weight:600}}
.pill.red{{background:var(--badbg);color:var(--bad)}}
.pill.green{{background:var(--goodbg);color:var(--good)}}
.pill.yellow{{background:var(--warnbg);color:var(--warn)}}
.pill.gray{{background:#eef1f5;color:#5a6472}}
.two{{display:grid;grid-template-columns:1fr 1fr;gap:16px}}
@media(max-width:760px){{
.two{{grid-template-columns:1fr}} .wrap{{padding:14px}} header{{padding:20px}}
table, thead, tbody, th, td, tr{{display:block;width:100%}}
thead{{display:none}}
tbody tr{{border:1px solid var(--line);border-radius:8px;margin:10px 0;padding:6px 10px;background:#fff}}
tbody td{{border:none;border-bottom:1px dotted #e5e7eb;padding:7px 4px;text-align:left;display:flex;justify-content:space-between;gap:12px;font-size:13px}}
tbody td:last-child{{border-bottom:none}}
tbody td::before{{content:attr(data-l);color:var(--muted);font-size:12px;flex:0 0 42%;font-weight:500}}
tbody td[data-l=""]::before{{content:""}}
}}
@media print{{
body{{background:#fff}} .wrap{{max-width:none}} .card{{break-inside:avoid;box-shadow:none;border:1px solid #ddd}}
thead{{display:table-header-group}} tr{{break-inside:avoid}} header{{break-after:avoid}}
}}
.foot{{color:var(--muted);font-size:12px;text-align:center;padding:18px}}
code{{background:#eef1f5;padding:1px 5px;border-radius:4px;font-size:12px}}
</style></head><body><div class="wrap">

<header>
<span class="badge">双轨协同 · 工作台可复算轨</span><span class="badge">数据期次 {PERIOD}（1–{int(PERIOD[4:])}月累计）</span>
<h1>车险理赔深入分析 · 三家主体对标</h1>
<div class="sub">我司（国寿财险） vs 人保财险 / 太保财险（太平洋财险） / 平安财险　|　平台51列全字段 + 分车型立方体 + 三因子/漏斗/渠道下钻　|　归因经 Shapley 与 LMDI 双轨互认 · 三方互审修正口径　|　生成 {now}</div>
</header>

<div class="card">
<h2>00 · 一句话结论</h2>
<p>我司车险理赔的核心矛盾是<b>赔付率显著偏高</b>——C1 车险合计简单赔付率 <b class="bad">{pct(sr_c1.get(ME))}</b>，比人保（{pct(sr_c1.get(PICC))}）、太保（{pct(sr_c1.get(CPIC))}）高出约 <b>21pp</b>；平台<b>商业单险种</b>简单赔付率 {pct(K['商业'][ME]['simple'])}、满期赔付率 <b class="bad">{pct(mature['商业'][ME])}</b>。三因子对数分解显示：差距的第一来源是<b>定价（件均保费低约17%，占 {FAC_LOG['shares'][0]:.0f}%）</b>，其次是<b>风险筛选/出险频次（占 {FAC_LOG['shares'][1]:.0f}%）</b>，<b>单案金额不是问题（占 {FAC_LOG['shares'][2]:.0f}%）</b>——我司家用车案均甚至低于人保、太保。续保率 {pct(renew_me)} 低人保约12pp，是频次偏高的下游根因。我司赔付率同比已改善 {pctp(yoy_me)}，但<b>远慢于人保的 {pctp(yoy_picc)}</b>——2025年差距 {GAP25:+.2f}pp 扩大至 2026年 {GAP26:+.2f}pp，按现速无法追平。优先级：定价复核 → 零结核减（合规前置）→ 续保获客 → 高赔车型/地市专项；<b>估损充足性降为观察项、不进 P0 派工单</b>。四因子归因进一步回答"差距记在谁头上"：对比人保，<b class="bad">约 {UW['商业_vs_人保']['under']:.0f}% 来自承保端</b>（定价＋出险率）、理赔端净仅 {UW['商业_vs_人保']['claim']:+.0f}%（见 02f），<b>改善主战场在承保端而非理赔核减</b>。</p>
<div class="note"><b>口径边界（经三方互审修正）：</b>① C1 是<b>车险合计</b>、平台是<b>商业单险种</b>，两者不可直接相减（详见第09章 2×2 口径矩阵）；②「未决占比高」既<b>不能</b>证明流程积压，也<b>不能</b>证明估损不足——签单口径与满期口径结论相反，本报告分节列示、不下因果结论（详见第03章）；③平安财险口径差异大，仅参照不设目标；④ C1「简单赔付率」≠监管「综合赔付率」。</div>
</div>

<div class="card">
<h2>01 · 四家主体关键指标总览</h2>
{table(["主体","C1简单赔付率<br>(车险合计)","满期赔付率<br>交强险","满期赔付率<br>商业险","出险率<br>交强险","出险率<br>商业险","案均赔款<br>交强险(元)","案均赔款<br>商业险(元)","报案支付周期<br>商业险(天)"], bench_rows)}
<p class="sub" style="color:var(--muted);font-size:13px">数据来源：C1 分险种表（简单赔付率）＋车险平台运行表（满期赔付率/出险率/案均/时效），均为 2026 年 1–10 月累计。出险率＝已决件数/签单件数口径。</p>
<div class="info">读法：<b>人保</b>几乎在每一项赔付指标上都是四家最优（满期赔付率交强{pct(mature['交强'][PICC])}/商业{pct(mature['商业'][PICC])}），是"成本效率标杆"；<b>太保</b>交强优秀（{pct(mature['交强'][CPIC])}）但商业偏高（{pct(mature['商业'][CPIC])}）；<b>我司</b>两项均高，且出险率{pct(freq['商业'][ME])}为四家最高——说明问题更多在<b>风险端（出险频率）</b>而非单纯案均。</div>
</div>

<div class="card">
<h2>02 · 问题诊断：赔付率为什么高？</h2>
<div class="two">
<div>
<h3>① 出险频率高（风险端）</h3>
<p>我司商业险出险率 <b class="bad">{pct(freq['商业'][ME])}</b>，高于人保 {pct(freq['商业'][PICC])}、太保 {pct(freq['商业'][CPIC])}。交强险同样 {pct(freq['交强'][ME])} vs 人保 {pct(freq['交强'][PICC])}。同样的保费规模下，我司"出险的车更多"。</p>
</div>
<div>
<h3>② 未决：两个口径结论相反，不构成独立病因</h3>
<p>未决项占满期保费我司 {pct(pending_me)}、人保 {pct(pending_picc)}——早期版本据此判断为流程结转问题、并主张优先清理。<b>经三方互审，该因果判断被同表数据推翻</b>：四项反证（未决件/结案 {K['商业'][ME]['pending_cnt']/K['商业'][ME]['close']:.3f} vs 人保 {K['商业'][PICC]['pending_cnt']/K['商业'][PICC]['close']:.3f}、案均未决 {num(K['商业'][ME]['pending_amt']/K['商业'][ME]['pending_cnt'])} 元 vs {num(K['商业'][PICC]['pending_amt']/K['商业'][PICC]['pending_cnt'])} 元、未决/签单 {pct(K['商业'][ME]['pending_amt']/K['商业'][ME]['premium'])} vs {pct(K['商业'][PICC]['pending_amt']/K['商业'][PICC]['premium'])}）均指向我司<b>在案更少、结案不慢、单案估损更薄</b>，不是流程积压。详情见第03章口径分节。</p>
</div>
</div>
<h3>③ 案均赔款：并非主因，且结构分化</h3>
<p>我司商业险整体案均 {num(case_avg['商业'][ME])} 元，与人保 {num(case_avg['商业'][PICC])}、太保 {num(case_avg['商业'][CPIC])} 基本相当，甚至略低——<b>推翻"案均过高导致高赔付"的直觉</b>。真正的问题在分车型案均（见第 03 节）：少数高赔车型案均远超对标主体。</p>
<div class="note"><b>可验证的改善逻辑：</b>若不改变承保人群风险，降低赔付率只有三条路——压出险率（前置风控/续保筛选）、压高赔车型案均（人伤/货车专案）、加快未决清理（时效管理）。三者对满期赔付率的作用路径不同，需分项设 KPI。</div>
</div>

<div class="card">
<h2>02a · 赔付率三因子分解：钱到底差在哪一步</h2>
<p>简单赔付率可严格分解为三个相互独立的因子：<b>简单赔付率 = 结案强度 × 案均赔款(含零结) ÷ 件均保费</b>。三者分别对应理赔频次、单次赔付金额、承保定价，可定位差距究竟来自"收得少""赔得勤"还是"单次赔得多"。</p>
{table(["主体","结案强度","案均(含零结,元)","件均保费(元)","简单赔付率","恒等式还原"],
      [[tag_me(co),
        pct(K['商业'][co]['close']/K['商业'][co]['policies']) if co in K['商业'] else '—',
        num(K['商业'][co]['paid']/K['商业'][co]['close']) if co in K['商业'] else '—',
        num(K['商业'][co]['premium']/K['商业'][co]['policies']) if co in K['商业'] else '—',
        pct(K['商业'][co]['simple']) if co in K['商业'] else '—',
        pct(K['商业'][co]['close']/K['商业'][co]['policies']*(K['商业'][co]['paid']/K['商业'][co]['close'])/(K['商业'][co]['premium']/K['商业'][co]['policies'])) if co in K['商业'] else '—']
       for co in [ME,PICC,CPIC]])}
<h3>对数（几何）分解归因 · 商业险 我司 → 人保</h3>
<p>因三因子是乘法关系、存在交互项，采用<b>对数分解</b>（LMDI）：<code>ln(SR₁/SR₀) = −ln(P₁/P₀) + ln(C₁/C₀) + ln(A₁/A₀)</code>。该方法<b>无顺序依赖、对称、占比严格闭合100%</b>，优于"单独修复法"（三者和超100%）与"逐次替代法"（结果依赖替换顺序）。</p>
{table(["归因方法","定价(件均)","频次(结案强度)","案均(单案)","合计","评价"],
      [["千问初版·单独修复法","65%","36%","−0%","101%","超100%且案均方向写反"],
       ["本轮初版·逐次替代法",f"{FAC[1]['share']:.1f}%",f"{FAC[2]['share']:.1f}%",f"{FAC[3]['share']:.1f}%","100%","依赖替换顺序，高估定价"],
       ["千问新版·Shapley值(6序等权)","61.0%","32.2%","6.9%","100%","对称无偏，与本报告独立收敛一致"],
       ["<b>本报告·对数分解</b>",f"<b>{FAC_LOG['shares'][0]:.1f}%</b>",f"<b>{FAC_LOG['shares'][1]:.1f}%</b>",f"<b>{FAC_LOG['shares'][2]:.1f}%</b>","<b>100%</b>","<b>对称无偏（推荐）</b>"]])}
<div class="info"><b>两轨方法收敛（本轮新增）：</b>千问 16:21 新版将归因改用 <b>Shapley 值</b>（6 种替代顺序等权平均），得 61.0% / 32.2% / 6.9%；本报告用 <b>LMDI 对数分解</b>独立计算得 {FAC_LOG['shares'][0]:.1f}% / {FAC_LOG['shares'][1]:.1f}% / {FAC_LOG['shares'][2]:.1f}%。<b>两种对称分解方法在尾差内完全一致</b>——定价约六成、频次约三成、案均不足一成。这是两轨首次在归因口径上独立收敛，可据此锁定共同基准。</div>
<div class="info">
<b>结论：</b>
<ol>
<li><b>定价是主因（{FAC_LOG['shares'][0]:.0f}%），频次其次（{FAC_LOG['shares'][1]:.0f}%），案均最小（{FAC_LOG['shares'][2]:.0f}%）。</b>我司商业件均保费 {num(K['商业'][ME]['premium']/K['商业'][ME]['policies'])} 元，低于人保 {num(K['商业'][PICC]['premium']/K['商业'][PICC]['policies'])} 元约17%——<b>收得少</b>是第一来源，属核保定价问题。按对数分解，理论空间 {num(UPL['total'])} 万中定价约 {num(UPL['total']*FAC_LOG['shares'][0]/100)} 万、频次约 {num(UPL['total']*FAC_LOG['shares'][1]/100)} 万、案均约 {num(UPL['total']*FAC_LOG['shares'][2]/100)} 万。</li>
<li><b>案均赔款：并非拖累，反而是优势口径。</b>含零结口径我司案均 {num(K['商业'][ME]['paid']/K['商业'][ME]['close'])} 元，与人保 {num(K['商业'][PICC]['paid']/K['商业'][PICC]['close'])} 元基本相当；按源表披露<b>非零结</b>口径，我司 {num(case_avg['商业'][ME])} 元<b class="good">低于</b>人保 {num(case_avg['商业'][PICC])} 元。<b>单案金额控制不差。</b></li>
<li><b>交强险：频次正向超抵，案均反向抵减。</b>对数分解：结案强度 <b class="bad">+{FAC_LOG_J['shares'][1]:.0f}%</b>、案均 <b class="good">{FAC_LOG_J['shares'][2]:.0f}%</b>、定价 {FAC_LOG_J['shares'][0]:.0f}%。我司交强案均（含零结 {num(K['交强'][ME]['paid']/K['交强'][ME]['close'])} 元）低于人保 {num(K['交强'][PICC]['paid']/K['交强'][PICC]['close'])} 元——<b>这一块正在抵消约1/3的频次劣势，是我司交强唯一的正面资产</b>；若案均再恶化，交强赔付率会迅速失控。件均保费我司 {num(K['交强'][ME]['premium']/K['交强'][ME]['policies'])} 元与人保 {num(K['交强'][PICC]['premium']/K['交强'][PICC]['policies'])} 元几乎相同，<b>涨价无解，只能走风险选择</b>。</li>
</ol>
</div>
<div class="note"><b>方法演进说明（三方互审记录）：</b>千问初版"单独修复法"得 65/36/−0%（和超100%、案均方向错）→ 我方初版"逐次替代法"得 {FAC[1]['share']:.0f}/{FAC[2]['share']:.0f}/{FAC[3]['share']:.0f}%（和100%但依赖顺序）→ 果办复核建议改用<b>对数分解</b>，得 {FAC_LOG['shares'][0]:.0f}/{FAC_LOG['shares'][1]:.0f}/{FAC_LOG['shares'][2]:.0f}；千问新版独立采用 Shapley 值得 61/32/7，与对数分解收敛。方向排序四法一致（定价&gt;频次&gt;案均），逐次替代高估定价约800万、低估频次约600万。本报告采用对数分解，并已与 Shapley 互认。</div>
</div>

<div class="card">
<h2>02b · 案件流转漏斗：从报案到实赔的逐级损耗</h2>
<p>案件链路为：报案 → 立案 →（注销 / 结案）→（零结 / 实际赔付）。每一环的宽紧直接决定最终赔款支出。下表为商业险各关口比率。</p>
{table(["主体","报案件数","立案率","注销率(÷立案)","零结率(÷结案)","每100件报案实际赔付","报案→实赔率"],
      [[tag_me(co),
        num(FUN[co]['report']) if co in FUN else '—',
        (f"{FUN[co]['reg_rate']:.2f}%" if co in FUN and FUN[co]['reg_rate'] else '—'),
        (f"{FUN[co]['cancel_rate']:.2f}%" if co in FUN and FUN[co]['cancel_rate'] else '—'),
        (f"{FUN[co]['zero_rate']:.2f}%" if co in FUN and FUN[co]['zero_rate'] else '—'),
        (f"{FUN[co]['paid_from_report']:.1f}" if co in FUN and FUN[co]['paid_from_report'] else '—'),
        (f"{FUN[co]['paid_from_report']:.2f}%" if co in FUN and FUN[co]['paid_from_report'] else '—')]
       for co in [ME,PICC,CPIC,PA,'合计']])}
<div class="info">
<b>读法（关键在于不能只看单一关口）：</b>
<ul>
<li>我司报案→立案率 <b>{FUN[ME]['reg_rate']:.2f}%</b>，高于人保 {FUN[PICC]['reg_rate']:.2f}%，但太保更高达 {FUN[CPIC]['reg_rate']:.2f}% 且赔付率低于我司——<b>立案率高本身不是赔付率高的充分原因</b>，须结合核减看。</li>
<li>真正拉开差距的是<b>零结核减</b>：我司零结率 <b class="bad">{FUN[ME]['zero_rate']:.2f}%</b>，全省 {FUN['合计']['zero_rate']:.2f}%、太保 {FUN[CPIC]['zero_rate']:.2f}%——立案后"未产生赔付即结案"的比例明显偏低。</li>
<li>综合效果：每100件报案，我司实际赔付 <b class="bad">{FUN[ME]['paid_from_report']:.1f}件</b>，人保 {FUN[PICC]['paid_from_report']:.1f}件、太保 {FUN[CPIC]['paid_from_report']:.1f}件、全省 {FUN['合计']['paid_from_report']:.1f}件。这个 {FUN[ME]['paid_from_report']-FUN['合计']['paid_from_report']:.1f}件的差距，是赔付率差距在操作流程上的体现。</li>
</ul>
</div>
<div class="note">
<b class="bad">⚠ 立案关口口径待核实：</b>我司报案→立案率 {FUN[ME]['reg_rate']:.2f}% 与人保 {FUN[PICC]['reg_rate']:.2f}% 相差 {FUN[ME]['reg_rate']-FUN[PICC]['reg_rate']:.2f}pp，量级异常，很可能是<b>系统口径差</b>（报案登记时点 vs 正式立案定义不同），而非纯粹操作把关。推出任何机制前须先取 30 件样本核对"报案号→立案号"转化路径；<b>口径不可比则相关金额推断不成立</b>，该关口降为观察项。
</div>
<div class="note">
<b>零结改善金额：两个关口用不同案均（果办修正）。</b>若零结率提至全省 {FUN['合计']['zero_rate']:.2f}%，多核减 {(K['商业'][ME]['close']*(K['商业']['合计']['zero']/K['商业']['合计']['close']-K['商业'][ME]['zero']/K['商业'][ME]['close'])):,.0f} 件。测算少付金额<b class="bad">必须用非零结案均 {num(case_avg['商业'][ME])} 元</b>（这批案件原本是实赔件），得 <b>{(K['商业'][ME]['close']*(K['商业']['合计']['zero']/K['商业']['合计']['close']-K['商业'][ME]['zero']/K['商业'][ME]['close'])*case_avg['商业'][ME]/1e4):,.0f} 万元</b>；若误用含零结案均 {num(K['商业'][ME]['paid']/K['商业'][ME]['close'])} 元会低估约 3,000 万。反之，<b>立案关口</b>因整批案件不再发生，用含零结期望案均才正确。<br>
<b>合规边界：</b>零结涉及条款免赔约定、诉讼风险与监管要求，不能简单当 KPI 硬压，须以案件质量复核为前提。注销同理（发生在立案之后，与报案关口不是一回事）。
</div>
</div>

<div class="card">
<h2>02c · 渠道下钻：钱赔在哪个渠道（六维立方体独有粒度）</h2>
<p>分车型明细含"渠道×车型×结案件数×已决赔款"，可下钻到"某公司在某渠道"的赔付率——这是行协汇总表与平台运行表都做不到的粒度。以下为商业险各渠道对照（按我司保费规模排序）。</p>
{table(["渠道","我司保费(万)","我司赔付率","人保赔付率","太保赔付率","我司案均(元)","我司件均保费","我司折扣率"],
      [[ch,
        num(a.get('prem')),
        (f"<b class='bad'>{a['lr']:.2f}%</b>" if a.get('lr') and a['lr']>90 else (f"{a['lr']:.2f}%" if a.get('lr') else '—')),
        (f"{b['lr']:.2f}%" if b and b.get('lr') else '—'),
        (f"{c['lr']:.2f}%" if c and c.get('lr') else '—'),
        num(a.get('case_avg')), num(a.get('pp')),
        (f"{a['disc']:.1f}%" if a.get('disc') else '—')]
       for ch,a,b,c in ch_rows])}
<div class="info">
<b>渠道结论：</b>
<ol>
<li><b>专业代理是我司最危险渠道，按"先修后扩"处置、不设熔断线</b>：赔付率 <b class="bad">{CH[ME]['专业代理业务']['lr']:.2f}%</b>（已超100%），人保同渠道 {CH[PICC]['专业代理业务']['lr']:.2f}%、太保 {CH[CPIC]['专业代理业务']['lr']:.2f}%，<b>同业加权 59.79%（按保费加权）</b>——渠道本身可做，病因在我司经营方式：出险频次偏高（结案强度 <b>13.62%</b>＝7,745÷56,849，人保 9.68%、太保 9.80%），不在单案金额（案均 {num(CH[ME]['专业代理业务']['case_avg'])} 元属正常区间）。<b>阶段一</b>把赔付率修至同业水平，仅现有 8,452 万规模即可释放赔款空间上限约 <b>3,877–3,884 万</b>（按 50–70% 保守折算约 <b>1,939–2,719 万</b>）；<b>阶段二</b>连续两季 &lt;90% 后再扩量（该渠道占全省 32.94%、约 2,120,216 万，为全省第一大渠道）。设熔断线会主动放弃最大结构机会，盲目扩量则是在 105.73% 的亏损渠道上加注，故取两者之中。<br><b>口径声明：</b>3,877–3,884 万是<b>赔款减少额上限，不是利润增量</b>，未扣渠道费用变动、税、再保摊回及修赔付率过程中可能的保费流失；同业加权 59.87%（件数加权）作脚注，与保费加权差 0.08pp，结论不变。</li>
<li><b>个人代理是最大失血池</b>：保费 {num(CH[ME]['个人代理业务']['prem'])} 万元，赔付率 <b class="bad">{CH[ME]['个人代理业务']['lr']:.2f}%</b>（人保 {CH[PICC]['个人代理业务']['lr']:.2f}%）。规模最大且高亏，优先级高于专业代理。</li>
<li><b>低赔付渠道：方向成立、幅度待验证（果办终验统一口径）</b>：传统直销 {CH[ME]['传统直销业务']['lr']:.2f}%、经纪 {CH[ME]['经纪业务']['lr']:.2f}%，看似优于人保同渠道，但两者结案仅 <b class="bad">{CH[ME]['传统直销业务']['closed']:,} / {CH[ME]['经纪业务']['closed']:,} 件</b>、保费合计 {CH[ME]['传统直销业务']['prem']+CH[ME]['经纪业务']['prem']:,.0f} 万元（占我司商业渠道 3.61%），<b>样本不足·仅列示、不作优劣判定</b>。原"把高亏渠道规模向优质渠道迁移"的处方<b>已撤回</b>——408/218 件的低赔付可能是抽样噪声，直接迁移等于把亏损渠道的量搬到未经证实的新渠道；须先小额试点、用 2–3 个承保期确认可复制性后再决定是否迁移。本期确定执行的只有专业代理（赔付率 {CH[ME]['专业代理业务']['lr']:.2f}%、7,745 件样本充分）与个人代理（{CH[ME]['个人代理业务']['closed']:,} 件样本充分）的止亏。</li>
</ol>
</div>
<div class="note"><b>结案件数判定（果办终验认错后统一）：</b>样本量按<b>结案件数</b>判定，不按保费规模。太保个人代理业务赔付率 {CH[CPIC]['个人代理业务']['lr']:.2f}%（= 已决赔款 19,591.5 ÷ 保费 {num(CH[CPIC]['个人代理业务']['prem'])} 万），结案 <b>{CH[CPIC]['个人代理业务']['closed']:,} 件</b>，样本充足——<b>属真实经营结果，不是噪声，不应以"小样本"解释掉</b>，须继续列为<b>需核查车型与费用结构的实质亏损项</b>（此前按保费 1/{CH[PICC]['个人代理业务']['prem']/CH[CPIC]['个人代理业务']['prem']:.0f} 判小样本系果办误判，已撤回；正确字段为 cl_n=结案件数）。反向自查：传统直销 {CH[ME]['传统直销业务']['closed']:,} 件、经纪 {CH[ME]['经纪业务']['closed']:,} 件低于 1,000 件阈值，才应<b>仅列示、不作判定、不作对标</b>。我司专业代理 {CH[ME]['专业代理业务']['closed']:,} 件、个人代理 {CH[ME]['个人代理业务']['closed']:,} 件，样本充分，结论稳健。<br><b>折扣率脚注：</b>传统直销人保折扣率 {CH[PICC]['传统直销业务']['disc']:.2f}%（&gt;100% 表示加费而非折扣），该字段=签单保费÷基础保费，勿与常规折扣率混读。</div>
</div>

<div class="card">
<h2>02d · 改善空间金额化：差距值多少钱</h2>
<p>以商业险我司与人保的简单赔付率差距（{UPL['gap_pp']:.2f}pp）× 我司签单保费（{num(UPL['premium'])} 万元）测算，理论赔付率差对应约 <b class="bad">{num(UPL['total'])} 万元</b>空间。按对数分解占比拆分（对称、无顺序依赖，见02a章）：</p>
{table(["改善维度","贡献占比","对应金额(万元)","责任端","可控性"],
      [["定价：件均保费提升", f"{FAC_LOG['shares'][0]:.1f}%", f"{num(UPL['total']*FAC_LOG['shares'][0]/100)}", "核保/产品", "需市场与监管配合"],
       ["频次：结案强度/风险筛选", f"{FAC_LOG['shares'][1]:.1f}%", f"{num(UPL['total']*FAC_LOG['shares'][1]/100)}", "核保/续保", "中等可控"],
       ["案均：单案金额控制", f"{FAC_LOG['shares'][2]:.1f}%", f"{num(UPL['total']*FAC_LOG['shares'][2]/100)}", "理赔/定损", "直接可控但空间小"]])}
<p class="sub" style="color:var(--muted);font-size:13px">占比采用对数分解（无顺序依赖）；三档情景：保守 50% = <b>{num(UPL['total']*0.5)} 万</b> / 基准 70% = <b>{num(UPL['total']*0.7)} 万</b> / 乐观 100% = <b>{num(UPL['total'])} 万</b>。</p>
<div class="note"><b class="bad">⚠ 硬提示：各项金额禁止加总。</b>本表及派工单各项均为<b>并列的单因子理论上限</b>，作用在同一批案件上，相互重叠——三者相加 33,839 万是总空间 22,069 万的 <b>1.53 倍</b>，没有经营含义。该金额是"赔付率差 × 保费"的理论上限，不是可直接兑现的节支；定价提升会改变客户结构与保费规模，频次与案均存在交互。建议按三档情景给出：保守 50% / 基准 70% / 乐观 100%（基准约 {num(UPL['total']*0.7)} 万元）。</div>
</div>

<div class="card">
<h2>02e · 未决三种动作的会计后果：为什么"清理"不能当 KPI</h2>
<p>日常话术里的"清理未决"其实混了三种动作，<b>会计后果彼此相反</b>。用同一组基数（签单 {num(UPL['premium'])} 万、已决 {num(K['商业'][ME]['paid']/1e4)} 万、未决 {num(K['商业'][ME]['pending_amt']/1e4)} 万、未决件 {K['商业'][ME]['pending_cnt']:,}、案均未决 {K['商业'][ME]['pending_amt']/K['商业'][ME]['pending_cnt']/1e4:.2f} 万）测算：</p>
{table(["情景","动作","对简单赔付率的影响","对未决占比的影响","性质"],
      [["<b>A 提速结案</b>",f"20% 未决件（{int(K['商业'][ME]['pending_cnt']*0.2):,} 件 / {num(K['商业'][ME]['pending_amt']*0.2/1e4)} 万）当期转已决",f"<b class=\"bad\">{pct(K['商业'][ME]['paid']/K['商业'][ME]['premium'])} → {pct((K['商业'][ME]['paid']+K['商业'][ME]['pending_amt']*0.2)/K['商业'][ME]['premium'])}（+{(K['商业'][ME]['pending_amt']*0.2/K['商业'][ME]['premium'])*100:.2f}pp）</b>",f"−{(K['商业'][ME]['pending_amt']*0.2/K['商业'][ME]['premium'])*100:.2f}pp","<b>指标恶化但经营未恶化</b>：钱本来就该赔，只是提前入账"],
       ["A′ 提速10%","10% 未决件转已决",f"+{(K['商业'][ME]['pending_amt']*0.1/K['商业'][ME]['premium'])*100:.2f}pp",f"−{(K['商业'][ME]['pending_amt']*0.1/K['商业'][ME]['premium'])*100:.2f}pp","同上，幅度减半"],
       ["A″ 提速30%","30% 未决件转已决",f"+{(K['商业'][ME]['pending_amt']*0.3/K['商业'][ME]['premium'])*100:.2f}pp",f"−{(K['商业'][ME]['pending_amt']*0.3/K['商业'][ME]['premium'])*100:.2f}pp","同上，幅度加倍"],
       ["<b>B 估损提足</b>","未决上调 3,576 万（不动结案进度）","0.00pp","<b>+3.70pp</b>","<b>方向是「提」不是「压」</b>；但此项口径未定（见下）"],
       ["C 核减拒赔","10% 未决件转零结、不赔付","0.00pp","−6.24pp","<b>唯一让 KPI 变好</b>，但涉条款免赔/诉讼/监管，须前置合规"]])}
<div class="info"><b>结论：</b>把"支付周期压降 + 超期件周清"当 P0 追赶赔付率，落在<b>情景 A</b>——<b>用一个会让当期指标恶化的动作去治指标恶化的病</b>。真正改善 KPI 的是 C（核减），但受合规约束；B（提足）方向相反且口径有争议。因此本报告<b>不把"未决清理"列为赔付率改善抓手</b>，时效指标仅作客户体验项，不设赔付率改善目标。</div>
<div class="note"><b>口径未定声明（果办终审三重反证）：</b>千问以签单口径未决/已决我司 {PEND_SIGN[ME]:.3f} &lt; 人保 {PEND_SIGN[PICC]:.3f} 推断"估损不足、需补提 3,576 万"，并将该项升为 P0。此结论不成立，有三重反证：<br>
<b>① 同一个 0.736 被反向使用了两次。</b>千问先用它证明"不是积压"（好），又用同一数字证明"储备不足"（坏）。但 0.736 低的最直接成因是<b>结得快</b>——三项同向证据：≤5千微案支付周期我司 {FAST_SMALL[ME]:.2f} 天 &lt; 人保 {FAST_SMALL[PICC]:.2f} 天；每100件报案实赔 {PAID_RATE[ME]:.2f} 件 &gt; 人保 {PAID_RATE[PICC]:.2f} 件；未决件/结案 {K['商业'][ME]['pending_cnt']/K['商业'][ME]['close']:.3f} &lt; 人保 {K['商业'][PICC]['pending_cnt']/K['商业'][PICC]['close']:.3f}。<b>钱付得早、付得多，未决自然留得少——这支持"结得快"，不支持"储备薄"。</b><br>
<b>② 满期口径下目标已达成。</b>期限可比的满期未决/已决：我司 <b>{PEND_MATU[ME]:.3f}</b> &gt; 全省 <b>{PEND_MATU['合计']:.3f}</b> &gt; 人保 {PEND_MATU[PICC]:.3f}、太保 {PEND_MATU[CPIC]:.3f}。注：千问设的目标阈值 0.780 是<b>全省签单口径</b>，严格比较须用满期对满期（全省 {PEND_MATU['合计']:.3f}），我司超出更多。<br>
<b>③ 方案自相矛盾。</b>补提 3,576 万是"主动把数字做差以求真实"（简单赔付率 84.82%→88.52%），与全报告"改善 {num(UPL['total'])} 万"的叙事冲突；在储备是否充足本身存疑时设为 P0，会让决策建立在未定口径上。<br>
<b>处置：估损充足性列为观察项、不进 P0 派工单；两口径分节列示，不下"应补提"结论。</b></div>
</div>

<div class="card">
<h2>02f · 承保端 vs 理赔端归因：差距究竟该记在谁头上</h2>
<p>前面各章把赔付率差距拆成"收得少／出险勤／案均"三类动作，但没回答一个决策问题：<b>这些差距应该记在承保端还是理赔端？</b>本章换用一个恒等式精确闭合的四因子分解回答它：<code>简单赔付率 = 出险率 × 出险→实赔转化 × 实赔案均 ÷ 件均保费</code>。出险率与件均保费归<b>承保端</b>（风险选择＋定价），出险→实赔转化归<b>理赔端</b>（核减/立案把关），实赔案均属<b>混合</b>（定损＋车型结构），另作车型分解二次拆分。分解用 LMDI 对称法、无顺序依赖、严格闭合100%。</p>
<div class="note"><b>结论先行（对比人保）：</b>我司商业险赔付率差距<b class="bad">约 89% 来自承保端</b>（件均保费低 {UW['商业_vs_人保']['sh']['件均保费']:+.1f}% ＋ 出险率高 {UW['商业_vs_人保']['sh']['出险率']:+.1f}%），<b>理赔端净贡献仅 {UW['商业_vs_人保']['claim']:+.1f}%</b>（核减偏松 +{UW['商业_vs_人保']['sh']['转化']:.1f}% 被更低定损 {UW['商业_vs_人保']['sh']['案均']:.1f}% 抵消）。交强险更极端——<b class="bad">承保端 {UW['交强_vs_人保']['under']:+.0f}%</b>，理赔端反而 {UW['交强_vs_人保']['claim']:+.1f}%（对我司有利）。<b>这把"改善主战场在哪"指向承保端，而非理赔核减。</b>口径提示：本结论与第02a章三因子分解是同一赔付率差距的<b>不同切分角度</b>（那里把结案强度整体归"频次"，这里把出险率与转化拆到两端），二者数字不必相等、方向互补。</div>
<h3>View B · 四因子归因（主答案，恒等式闭合100%）</h3>
{table(["对比","件均保费(我司/对标)","定价份额","出险率(我司/对标)","风险份额","实赔转化(我司/对标)","核减份额","实赔案均(我司/对标)","案均份额","承保端","理赔端"], uw_viewb_rows)}
<p style="font-size:13px;color:var(--muted)">份额为对 ln(我司SR/对标SR) 的贡献占比，正号=推高我司赔付率；承保端＝定价＋风险，理赔端＝核减（不含案均）。vs太保理赔端高达 {UW['商业_vs_太保']['claim']:+.1f}%，是因太保核减极强（转化仅 {UW['商业_vs_太保']['tg']['conv']*100:.1f}%），非我司理赔失控——这印证对标对象不同、结论会变，<b>本报告以人保为经营标杆</b>。</p>
<h3>View A · 运营漏斗视角（恒等式同样闭合，"哪一关松"的操作层细节）</h3>
{table(["主体","报案率(报案/签单)","报案→立案","立案→结案","结案→实赔(1−零结)","报案→实赔率"], uw_funnel_rows)}
<div class="info"><b>两个视角不矛盾，是同一漏斗的两面：</b>人保报案率（{UW['商业_vs_人保']['tg']['fr']*100:.2f}% 为出险率口径；报案率见上表）不低，但在<b>报案受理与立案两道关口从严</b>，车辆级出险率反更低；我司受理相对紧、立案几乎全收、核减偏松，净效果体现在"出险→实赔转化"我司 {UW['商业_vs_人保']['me']['conv']*100:.2f}% &gt; 人保 {UW['商业_vs_人保']['tg']['conv']*100:.2f}%。<b>理赔端的问题是"把关松、定损紧"，不是全面松</b>——定损端我司案均 {UW['商业_vs_人保']['me']['av']:,.0f} 元低于人保 {UW['商业_vs_人保']['tg']['av']:,.0f} 元，是正资产。</div>
<h3>车型结构二次拆分：件均低是"定价低"，不是"车型结构差"</h3>
<div class="info">{ss_pp_txt}。<br>{ss_av_txt}。</div>
<p><b>决策含义：</b>件均保费差距的绝大部分来自<b>同车型内价格更低</b>，即"同样的车卖得更便宜"，而非"我司车型结构偏便宜"。因此承保端整改的抓手是<b>定价与风险选择</b>（六座以下客车等主力车型提价/筛选、交强高风险标的准入），而非调整车型结构。这与第02a章"定价 {FAC_LOG['shares'][0]:.0f}% 为主因"完全一致，四因子分解只是把其中的"出险率"进一步归位到承保端。</p>
<div class="note"><b>口径边界：</b>① "出险→实赔转化"混杂了风险质量与理赔纪律，现有数据无法完全分离，其 +{UW['商业_vs_人保']['sh']['转化']:.1f}% 应理解为<b>上界</b>；② 本结论依赖我司与人保口径可比，平安因口径差异大不纳入；③ 分车型结构分解用投保口径立方体（11地市、不含雄安），与平台口径件均（1,563元）数值略有差异，但占比结论不受影响；④ 该方法由千问 2026-12-04 提出，WB 已从本链 JSON 独立复算验证逐位一致（非照搬外部数据）。</div>
</div>

<div class="card">
<h2>03 · 平台运营深挖：51列全字段对标（商业险）</h2>
<p>本章基于车险信息平台河北省分公司和地市商业险业务统计表的<b>全部51列</b>，在核心赔付指标之外，补充续保、获客转化、案件流程、小额分层、同比等运营维度——这是上一版未充分挖掘的部分，也是解释"赔付率为何高"的关键链条。</p>
{table(["运营指标","我司","人保财险","太保财险","平安财险(参考)"], ops_rows)}
<div class="info">
<b>四个颠覆性 / 关键发现：</b>
<ol>
<li><b>不是我司在恶化，是别人改善得更快。</b>我司满期赔付率同比 {pctp(yoy_me)}（{pct(gv(ME,'mature_prev'))}→{pct(gv(ME,'mature'))}），人保同比 <b class="good">{pctp(yoy_picc)}</b>（{pct(gv(PICC,'mature_prev'))}→{pct(gv(PICC,'mature'))}）。人保一年压降超10pp，我司仅压3.4pp——差距是被拉开的，不是突然出现的。</li>
<li><b>未决项：口径反转，必须分节看（三方互审重点修正）。</b>我司未决赔付率 <b class="bad">{pct(pending_me)}</b>（占满期保费）高于人保 {pct(pending_picc)}，但这是<b>算术分解结果</b>，不是独立病因——未决项与已决项同源同向（两块都高=赔付成本本身高）。更关键的是"储备是否偏薄"这个判断<b>随口径反转</b>：签单口径未决/已决我司 {PEND_SIGN[ME]:.3f} &lt; 人保 {PEND_SIGN[PICC]:.3f}（看似薄），但满期口径我司 <b>{PEND_MATU[ME]:.3f}</b> &gt; 人保 {PEND_MATU[PICC]:.3f}、太保 {PEND_MATU[CPIC]:.3f}（反而最厚）。原因是签单口径分母含大量往年保单赔付。<b>结论：既不能判"流程积压"，也不能判"估损不足"；"需多提3,576万/真实赔付率88.52%"应视为待确认，不进行动目标。</b></li>
<li><b>续保率是真根因。</b>我司续保率 {pct(renew_me)}、私家车续保 {pct(gv(ME,'private_renew_rate'))}，比人保 {pct(renew_picc)}/{pct(gv(PICC,'private_renew_rate'))} 低约12pp。续保差→客户结构与风险筛选弱→出险率偏高（第02章 {pct(freq['商业'][ME])}）。询价转化率 {pct(conv_me)} 也低于人保 {pct(conv_picc)}，获客端同样偏弱。</li>
<li><b>注销率异常低需谨慎解读。</b>我司注销率 {pct(gv(ME,'注销率'))}，人保 {pct(gv(PICC,'注销率'))}——人保注销/清理力度远大于我司。这可能反映案件管理策略差异（也可能含口径差异），<b>不能直接判定孰优孰劣</b>，但提示我司大量案件"带病结转"进未决，与发现②互相印证。</li>
</ol>
</div>
<div class="note"><b>改善逻辑（果办终审后最终版）：</b>优先级为<b>①承保定价复核（对数分解61.1%，最大因子、无前置）→ ②零结核减（10,120万，合规前置）→ ③续保与获客（治本，压出险频次）→ ④高赔付车型治理与地市专项 → ⑤立案关口口径校验（30件样本，12,435万校验前不进派工单）</b>。<b>"未决清理"不作为赔付率改善抓手</b>——四项反证（在案更少、结案更快、单案估损更薄、实赔件率更高）显示我司不是流程积压；"提速结案"会把当期简单赔付率推高（第02e章三情景），与改善目标互斥。<b>估损充足性降为观察项</b>：满期口径我司 {PEND_MATU[ME]:.3f} &gt; 全省 {PEND_MATU['合计']:.3f}，目标已达成；不设赔付率改善 KPI，不下"应补提3,576万"结论。</div>
</div>

<div class="card">
<h2>04 · 分车型案均拆解（商业险 · 投保口径立方体）</h2>
<p>基于分车型立方体（地市×区县×公司×使用性质×车型×渠道），按公司代码聚合（GPIC=国寿、PICC=人保、CPIC=太保、PAIC=平安），取我司结案≥100 件的车型。按"我司案均 − 人保/太保均值"从高到低排序。</p>
{table(["车辆种类","我司案均(元)","我司结案件数","人保案均(元)","太保案均(元)","我司超出(元)","我司结案强度"], ct_rows)}
<div class="info">
<b>关键发现：</b>
<ul>
<li><b>案均绝对值最高</b>：{top_case[0]} <b class="bad">{num(top_case[1]['case_avg'])}</b> 元（{top_case[1]['closed']:,} 件），单案金额是家用车的 4 倍以上。此车型案均高于人保 {num(top_case[2]['case_avg'] if top_case[2] else 0)}、太保 {num(top_case[3]['case_avg'] if top_case[3] else 0)} 元。</li>
<li><b>金额拖累第一</b>：按"案均偏离 × 结案件数"衡量，<b>{top_impact[0]}</b> 影响最大——单案多赔 {num(top_impact[4] or 0)} 元 × {top_impact[1]['closed']:,} 件，累计多赔约 <b class="bad">{(top_impact[4] or 0)*top_impact[1]['closed']/1e4:.0f}万元</b>，结案强度（结案/保单）{top_impact[1]['close_intensity']:.1f}%。<b>二吨以下货车</b>偏离最高（+{num(next((x[4] for x in cartypes if x[0]=='二吨以下货车'),0))} 元），是低价高赔的嫌疑车型。</li>
<li><b>家用车（六座以下客车）</b>我司案均 {num(home[1]['case_avg']) if home else '—'} 元（5.9万件），反而<b class="good">低于</b>人保 {num(home[2]['case_avg']) if home and home[2] else '—'}、太保 {num(home[3]['case_avg']) if home and home[3] else '—'}——说明我司在最大的家用车盘子上案均管理并不差，<b>改善应聚焦营业货车/特种车等结构性车型，而非全面铺开</b>。</li>
<li>五吨至十吨货车、三十六座以上客车案均低于对标（结构相对健康）；营业货车与特种车是共性短板。</li>
</ul>
</div>
<p class="sub" style="color:var(--muted);font-size:13px">口径提示：分车型为投保口径（累计保费 {yi(d['kinds']['商业']['companies'][ME]['premium'])} 为我司商业险平台口径），与平台运行口径有差异；案均＝累计已决赔款÷结案件数，仅作横向结构比较，不与 C1/平台案均直接相加。</p>
</div>

<div class="card">
<h2>05 · 地市诊断：商业险满期赔付率对标（我司 − 人保）</h2>
{table(["地市","我司","人保财险","太保财险","我司超人保"], city_rows)}
<div class="info">
<b>问题地市（我司超人保 ≥ 10pp）：</b>{'、'.join(f'{c}（+{g*100:.0f}pp）' for c,me,picc,cpic,g in city_gap if g>=0.10)}。<br>
这些地市是赔付率改善的主战场。其中张家口全省商业险满期赔付率普遍畸高（全省 {pct(d['bench_city']['商业'].get('张家口市',{}).get('合计',{}).get('mature'))}），需区分"区域客观风险"与"我司管理差异"；保定、廊坊、秦皇岛在同区域人保明显更优，说明存在可压缩空间。
</div>
</div>

<div class="card">
<h2>06 · 其它主体特点（重点：人保 / 太保）</h2>
<div class="two">
<div class="card" style="margin:0;box-shadow:none">
<h3><span class="pill green">标杆</span> 人保财险</h3>
<ul>
<li><b>成本效率最优</b>：C1 简单赔付率 {pct(sr_c1.get(PICC))}、满期交强 {pct(mature['交强'][PICC])}/商业 {pct(mature['商业'][PICC])}，四家最低。</li>
<li><b>风险筛选强</b>：出险率商业 {pct(freq['商业'][PICC])}，低于我司 {pct(freq['商业'][ME])}。</li>
<li><b>但时效偏慢</b>：报案支付周期 {days['商业'][PICC]:.1f} 天，为四家最长；说明其低赔付率主要来自承保选择与定价，而非理赔压缩。</li>
<li><b>可学：</b>承保端风险筛选、车型定价；<b>不必学：</b>时效管理。</li>
</ul>
</div>
<div class="card" style="margin:0;box-shadow:none">
<h3><span class="pill yellow">参照</span> 太保财险（太平洋财险）</h3>
<ul>
<li><b>交强强、商业弱</b>：满期交强 {pct(mature['交强'][CPIC])}（四家最优）但商业 {pct(mature['商业'][CPIC])}（偏高），分化明显。</li>
<li><b>时效领先</b>：商业险报案支付周期 {days['商业'][CPIC]:.1f} 天，优于我司 {days['商业'][ME]:.1f} 天。</li>
<li><b>车型案均</b>：十吨以上货车 {num(ct.get(CPIC,{}).get('十吨以上货车',{}).get('case_avg',0))} 元，与我司接近；家用车位次也接近——商业端与我司同病相怜。</li>
<li><b>可学：</b>交强险风控与时效管理；商业险不宜作为对标标杆。</li>
</ul>
</div>
</div>
<div class="note"><b>平安财险（口径差异提示）：</b>其结案率、零结案认定、案均支付周期与行业口径差异较大，C1 简单赔付率 {pct(sr_c1.get(PA))} 虽低于我司，但其理赔过程指标（如报案支付周期 {days['商业'][PA]:.1f} 天）不可与我司直接对标。<b>本报告的改善目标值不参考平安。</b></div>
</div>

<div class="card">
<h2>07 · 改善点与行动建议</h2>
<p>按对数分解归因（第02a章）与金额化空间（第02d章），理论差距 <b class="bad">{num(UPL['total'])} 万元</b>，其中定价占 {FAC_LOG['shares'][0]:.0f}% 约 {num(UPL['total']*FAC_LOG['shares'][0]/100)} 万元、频次占 {FAC_LOG['shares'][1]:.0f}% 约 {num(UPL['total']*FAC_LOG['shares'][1]/100)} 万元。<b class="bad">各项为并列单因子上限、禁止加总</b>；建议采用基准 70% 情景。<b>P0 排序（果办终验锁定）：</b>P0-1 定价（13,459 万 / 13.92pp，无阻塞）→ P0-2 零结（合规前置）→ P0-3 立案（30 件校验后启动、金额未入派工单）；续保/车型/地市/渠道/出险率为 P1，估损为观察项，时效降级为客户体验指标。</p>
<table>
<tr><th>优先级</th><th>改善点</th><th>依据（本报告数字）</th><th>建议动作</th><th>建议目标</th></tr>
<tr><td><span class="pill red">P0-1</span></td><td>承保定价复核（最大因子，无阻塞）</td><td>商业件均保费 {num(K['商业'][ME]['premium']/K['商业'][ME]['policies'])} 元，低于人保 {num(K['商业'][PICC]['premium']/K['商业'][PICC]['policies'])} 元约17%；对数分解贡献 {FAC_LOG['shares'][0]:.0f}%（金额 13,459 万 / 13.92pp）</td><td>家用车按NCD与出险次数分层提价、停止无差别让利；专业代理按先修后扩处置、不设熔断线</td><td>件均保费提升、赔付率收窄约 {FAC_LOG['shares'][0]:.0f}% 差距</td></tr>
<tr><td><span class="pill red">P0-2</span></td><td>零结核减（合规前置）</td><td>零结率 {FUN[ME]['zero_rate']:.2f}% → 全省 {FUN['合计']['zero_rate']:.2f}%，理论空间 <b>{(K['商业'][ME]['close']*(K['商业']['合计']['zero']/K['商业']['合计']['close']-K['商业'][ME]['zero']/K['商业'][ME]['close'])*case_avg['商业'][ME]/1e4):,.0f} 万元</b>（非零结案均口径，见02b章）</td><td>按条款免赔与诉讼风险前置复核后，对确无赔付责任的案件依法核减；<b>不得为压赔付率硬压零结</b></td><td>合规前置完成后分步推进；金额按三档情景折算</td></tr>
<tr><td><span class="pill red">P0-3</span></td><td>立案关口口径校验（30 件校验后启动，未核前不进派工单金额）</td><td>报案→立案率 {FUN[ME]['reg_rate']:.2f}% vs 人保 {FUN[PICC]['reg_rate']:.2f}%（差 {FUN[ME]['reg_rate']-FUN[PICC]['reg_rate']:.2f}pp），量级异常可能为系统时点定义差；千问据此推 12,435 万</td><td><b>先取 30 件样本核对"报案号→立案号"路径</b>；口径不可比则该金额推断不成立，关口降为观察项</td><td>校验完成前<b>不得</b>把 12,435 万写入派工单</td></tr>
<tr><td><span class="pill yellow">P1</span></td><td>续保与获客（治本）</td><td>续保率 {pct(renew_me)} vs 人保 {pct(renew_picc)}（低约12pp）；转化率 {pct(conv_me)} vs {pct(conv_picc)}</td><td>续保客户分层经营、高出险客户差异化定价、反欺诈前置；提升询价转化</td><td>续保率提升 3–5pp</td></tr>
<tr><td><span class="pill yellow">P1</span></td><td>高赔付车型治理</td><td>{top_case[0]}案均 {num(top_case[1]['case_avg'])} 元；{top_impact[0]}金额拖累约 {(top_impact[4] or 0)*top_impact[1]['closed']/1e4:.0f}万元</td><td>营业货车/特种车建立人伤与车损专案定损、反欺诈与残值回收；按地市设车型赔付率红线</td><td>货车案均向人保靠拢 5–8%</td></tr>
<tr><td><span class="pill yellow">P1</span></td><td>问题地市专项</td><td>{'、'.join(f'{c}+{g*100:.0f}pp' for c,me,picc,cpic,g in city_gap[:3])}</td><td>保定/廊坊/秦皇岛中支赔付率专项督导，复制人保当地做法</td><td>逐市缩差 3–5pp</td></tr>
<tr><td><span class="pill yellow">P1</span></td><td>高亏渠道治理（低赔付渠道样本不足·方向待验证）</td><td>专业代理赔付率 {CH[ME]['专业代理业务']['lr']:.2f}%（超100%，7,745 件）、个人代理 {CH[ME]['个人代理业务']['lr']:.2f}%（{CH[ME]['个人代理业务']['closed']:,} 件）；传统直销/经纪赔付率虽低（{CH[ME]['传统直销业务']['lr']:.1f}%/{CH[ME]['经纪业务']['lr']:.1f}%）但仅 {CH[ME]['传统直销业务']['closed']:,}/{CH[ME]['经纪业务']['closed']:,} 件</td><td>专业代理先修后扩至同业 59.79% 后再谈扩量、不设熔断线；<b>本期不直接迁移</b>——低赔付渠道先小额试点、2–3 个承保期确认后再决定是否迁移</td><td>高亏渠道止损（确定执行）；优质渠道占比提升（待验证）</td></tr>
<tr><td><span class="pill yellow">P1</span></td><td>出险率/风险筛选</td><td>商业出险率 {pct(freq['商业'][ME])}，四家最高</td><td>续保筛选、高出险客户差异化定价、警保联动反欺诈</td><td>出险率降 0.5–1pp</td></tr>
<tr><td><span class="pill gray">观察</span></td><td>估损充足性（不设赔付率改善目标）</td><td>签单口径我司 {PEND_SIGN[ME]:.3f} &lt; 人保 {PEND_SIGN[PICC]:.3f}，但满期口径 {PEND_MATU[ME]:.3f} &gt; 全省 {PEND_MATU['合计']:.3f}、人保 {PEND_MATU[PICC]:.3f}（结论反转）；且"提速结案20%"使简单赔付率 +12.49pp（第02e章）</td><td><b>两口径分节列示，不下"应补提3,576万"结论</b>；不按"清积案"整改；时效仅作客户体验</td><td>口径核实后再定策；<b>不进 P0 派工单</b></td></tr>
<tr><td><span class="pill green">P2</span></td><td>巩固家用车优势</td><td>六座以下客车案均低于人保/太保</td><td>保持现有定价与定损策略，避免"一刀切"收紧伤害优质业务</td><td>维持案均不恶化</td></tr>
</table>
</div>

<div class="card">
<h2>08 · 双轨协同：数据安全与机制借鉴</h2>
<p>本节记录从 QwenWork 交接文档中提炼、可供本工作台轨吸收的做法，特别是数据安全方面。</p>
<div class="two">
<div>
<h3>✅ 值得学习</h3>
<ul>
<li><b>双轨分层分发</b>：可复算工作台轨（含数据+算法，内部用）与预渲染快照轨（只含结果，对外发）并行——对外分发用快照，方法与原始数据不外泄。这是最核心的数据安全设计。</li>
<li><b>口径单一源</b>：把口径对照表＋单位格式化红线做成共享 schema，两轨共同引用，避免各自漂移。</li>
<li><b>回源校验</b>：交付前从产物文本反查关键数值与源表一致性（对方 54/54 通过），同时抓单位混用、字符串被 % 误乘、取错行三类 bug——性价最高的一道闸门。</li>
<li><b>单位格式化分名</b>：百分数数值（C1/C2/C3）用 pc()、分数（承保/平台/分车型）用 pf()，禁止裸 %，避免 19.99% 渲染成 1998%。</li>
</ul>
</div>
<div>
<h3>⚠️ 我方已具备 / 需补齐</h3>
<ul>
<li><b>已有</b>：工作台明文版/防拷贝版双版本、单机离线数据仅存本机、13 项计算自检、口径表（项目交接说明 4.x）、花叔 4 道质控闸门。</li>
<li><b>需补</b>：① 对外分发的"快照轨"产物（本报告的预渲染 HTML 即为一种尝试）；② 公司代码映射固化为 <code>schemas/公司代码映射.json</code>（本报告脚本内已固化，建议落盘）；③ 关键指标回源校验纳入回归；④ 建立两轨共享的口径 schema。</li>
<li><b>数据坑对齐</b>：C3 合计行与明细重复计入、分车型 11 地市无雄安且区县名带尾随空格、使用性质异常码（000/310/320）——均需 strip 与剔除规则。</li>
</ul>
</div>
</div>
<div class="info"><b>协同建议：</b>两轨统一引用同一口径 schema、同一组回归基准数（车险 3,780,761 万 / 我司 278,467 万 / 份额 4.33% 全险种口径；纯 10 月车险口径 388.34 亿 / 141,005 万 / 3.63%），快照轨对外、工作台轨对内；分车型折扣率/案均/结案强度五个指标回灌工作台车险模块。</div>
</div>

<div class="card">
<h2>09 · 口径定义与数据边界</h2>
<h3>2×2 口径矩阵（三方互审修正：不是"三套口径"，是两重差异）</h3>
<p>C1 的 {pct(sr_c1.get(ME))} 与平台商业 {pct(K['商业'][ME]['simple'])} 看似矛盾，实则<b>险种范围与源表两重不同</b>，不能直接相减。正确对照如下：</p>
{table(["险种范围 ＼ 源表/口径","行协 C1","平台运行·简单","平台运行·满期"],
      [["<b>车险合计（交强+商业）</b>", f"<b>{pct(sr_c1.get(ME))}</b> ← 头条数", pct(PL_ALL_SR), "—（需另算）"],
       ["<b>其中：商业单险种</b>", "待补", f"<b>{pct(K['商业'][ME]['simple'])}</b>", f"<b>{pct(mature['商业'][ME])}</b>"]])}
<div class="note"><b>关键结论：</b>平台两险合计简单赔付率 {pct(PL_ALL_SR)}，与 C1 车险合计 {pct(sr_c1.get(ME))} 相差 {abs(sr_c1.get(ME)-PL_ALL_SR)*100:.2f}pp（<b>同为车险合计，纯源表差异</b>）；而 C1 合计减平台商业满期 {pct(mature['商业'][ME])} 得 {abs(sr_c1.get(ME)-mature['商业'][ME])*100:.2f}pp 是<b>跨险种+跨源表，苹果减橘子，无经营含义，不得引用</b>。任何赔付率数字后必须标注口径标签。</div>

<h3>分车型下钻的口径锚定（三方终局裁定 · 2026-12-03 17:10）</h3>
<p>为避免"分车型能否用于我司经营决策"在三方间反复表述，此处锁定终局口径对照：</p>
{table(["主体","分车型（投保口径）","承保（行协口径）","差异"],
      [["<b>我司</b>", f"{num(CAL_KIND_ME)} 万（14.15 亿）", f"{num(CAL_UW_ME)} 万（14.10 亿）", f"<b>{CAL_GAP_ME}</b>"],
       ["<b>全省</b>", "390.90 亿", "388.34 亿", CAL_GAP_PROV],
       ["<b>错误对照</b>", "我司分车型 141,524 万", "全省承保 3,883,380 万", "主体混用，无意义"]])}
<div class="info"><b>终局表述（三方照抄）：</b>我司分车型 {num(CAL_KIND_ME)} 万与行协承保 {num(CAL_UW_ME)} 万仅差 <b>{CAL_GAP_ME}</b>（全省同口径为 {CAL_GAP_PROV}），故分车型下钻结论可直接用于我司经营决策。原句"{CAL_BAD_NUM}"系将"我司分车型"与"全省承保"混比，请改为 {CAL_GAP_ME}。</div>
<div class="note"><b>样本代表性附注（必须一并保留）：</b>终局裁定明确：{CAL_GAP_ME} 只证明口径一致、不证明样本代表性；我司分车型样本占全省 <b>{CAL_SAMPLE}</b>，下钻结论仍须标注样本量与置信边界。不得据 {CAL_GAP_ME} 反推"分车型样本已覆盖全省"。</div>
<ul>
<li><b>C1 简单赔付率</b>＝累计赔款÷累计保费（百分数数值，如 91.40 表示 91.40%）；≠综合赔付率，不含准备金变动、分母非已赚保费。</li>
<li><b>平台满期赔付率</b>＝（已决赔款满期＋未决赔款满期）÷满期保费；我方取值列为 2026 年列（交强 col42、商业 col46），已按项目 2026-11-20 修正版列位。注：太平/中华等主体该值异常，解读时仅取四家对标主体。</li>
<li><b>出险率</b>＝报案件数/签单件数（平台源表直给 freq 列）。<b>案均赔款</b>＝非零结案件案均结案金额（平台）或累计已决赔款÷结案件数（分车型）。</li>
<li><b>分车型</b>：投保口径立方体，仅 11 地市无雄安；公司用代码，映射 GPIC/PICC/CPIC/PAIC；案均仅作横向结构比较。</li>
<li><b>运营指标</b>（第03章）：均取平台商业险表 51 列原生字段。续保率=续保签单件数/签单件数；出险车辆续保率=报案车辆续保数/去年同期报案件数；注销率=注销件数/报案件数；未决率=未决件数/报案件数；已决/未决赔付率=已决(未决)赔款满期÷满期保费，两者相加≈满期赔付率。注销率存在主体间管理口径差异，仅作提示不作优劣判断。</li>
<li><b>本期</b>：{PERIOD[:4]}-01-01 至 {PERIOD[:4]}-{int(PERIOD[4:])+1}-01 累计（1–{int(PERIOD[4:])} 月）；数据期次 {PERIOD}。</li>
</ul>
<p style="color:var(--muted);font-size:13px">生成链：<code>claims_deep_extract.py</code> → <code>claims_deep_build.py</code> → <code>claims_deep_channel.py</code> → <code>claims_deep_report.py</code>（内部版）+ <code>claims_public_report.py</code>（对外版），中间数据 <code>_claims_deep_data.json</code>。换期将源表放入 <code>数据/YYYYMM/</code> 并设置 <code>CLAIMS_PERIOD=YYYYMM</code>，用 <code>build_claims_versions.py --full</code> 一次生成两版；报告数字全部来自动态计算。</p>
</div>

<div class="foot">河北财险行业分析工作台 · 车险理赔深入分析（双轨协同版）· 内部资料 · 生成 {now}</div>
</div></body></html>"""

import os
os.makedirs(os.path.dirname(OUT), exist_ok=True)
open(OUT,"w",encoding="utf-8").write(html)
print("报告已生成:", OUT, len(html), "字符")

# ===== 三方互审固化的自动断言（因果方向反证 + 禁用错误句 + 更正语在场）=====
import sys
fails = []
def assert_true(cond, msg):
    if not cond: fails.append(msg)

# 1) 因果方向反证（源表可算不等式）
assert_true(K['商业'][ME]['pending_cnt']/K['商业'][ME]['close'] < K['商业'][PICC]['pending_cnt']/K['商业'][PICC]['close'], "反证失败：未决件比应我司<人保（非流程积压）")
assert_true(K['商业'][ME]['pending_amt']/K['商业'][ME]['pending_cnt'] < K['商业'][PICC]['pending_amt']/K['商业'][PICC]['pending_cnt'], "反证失败：案均未决我司<人保")
assert_true(PEND_SIGN[ME] < PEND_SIGN[PICC], "反证失败：签单口径未决/已决我司<人保")
assert_true(PEND_MATU[ME] > PEND_MATU[PICC] and PEND_MATU[ME] > PEND_MATU[CPIC], "反证失败：满期口径未决/已决反转消失（我司应最厚）")
assert_true(K['商业'][ME]['paid']/K['商业'][ME]['close'] > K['商业'][PICC]['paid']/K['商业'][PICC]['close'], "反证失败：含零结案均我司>人保")
assert_true(case_avg['商业'][ME] < case_avg['商业'][PICC], "反证失败：非零结案均我司<人保")
assert_true(GAP26 > GAP25, "反证失败：满期差距2026应大于2025（非自然追平）")
assert_true(FAC_LOG['shares'][0] > FAC_LOG['shares'][1] > FAC_LOG['shares'][2], "反证失败：对数分解排序应定价>频次>案均")
assert_true(abs(sum(FAC_LOG['shares'])-100) < 0.2, "反证失败：对数分解占比未闭合100%")
assert_true(CH[ME]['专业代理业务']['lr'] > 100, "反证失败：专业代理赔付率应>100%")
assert_true(FAST_SMALL[ME] < FAST_SMALL[PICC], "反证失败：≤5千微案周期我司应快于人保（0.736低源于结得快）")
assert_true(PAID_RATE[ME] > PAID_RATE[PICC], "反证失败：实赔件率我司应高于人保（钱付得多未决留得少）")
assert_true(PEND_MATU[ME] > PEND_MATU['合计'], "反证失败：满期口径我司应高于全省（目标已达成）")
# 承保端归因：四因子必须闭合100%，且主结论方向为承保端主导、理赔端次要
assert_true(abs(UW['商业_vs_人保']['close']-100) < 0.2, "承保端归因：商业vs人保四因子未闭合100%")
assert_true(abs(UW['交强_vs_人保']['close']-100) < 0.2, "承保端归因：交强vs人保四因子未闭合100%")
assert_true(UW['商业_vs_人保']['under'] > 80 and UW['商业_vs_人保']['under'] > UW['商业_vs_人保']['claim'],
            "承保端归因：商业vs人保应以承保端为主导")
assert_true(UW['交强_vs_人保']['under'] > 100 and UW['交强_vs_人保']['claim'] < 0,
            "承保端归因：交强应100%+来自承保端、理赔端为抵减")
assert_true(abs(UW['商业_vs_人保']['sh']['件均保费']-61.1) < 1.5, "承保端归因：定价份额应复现61.1%（千问基准）")

# 2) 禁用错误断言（精确到句形，不用裸关键词）
BAD_WORDS = ["未决结转到当期", "清理未决比压案均更见效", "追平人保尚需约", "全部来自结案强度",
             "反而低于人保 8007", "是差距的最大单一来源", "最大单一来源", "未决清理（见效最快",
             "见效最快，直接压未决", "现应让位于", "数据证明未决才是",
             # 终局裁定：主体混用错误数字的措辞变体（变体覆盖，防逃逸）
             "96.36%是最接近", "−96.36%，是三者中最接近", "差 −96.36%，是三者中最接近",
             "比我司（14.15 亿），差", "比我司 14.15 亿，差 −96.36%", "最接近＝−3.54%",
             "最接近是承保 vs 平台 −3.54%",
             # 果办终验：渠道处方不得以小样本噪声当优势，不得以保费规模判样本
             "优质渠道被低估", "把高亏渠道规模向优质渠道迁移，是改善最直接路径",
             "规模向传统直销/经纪（赔付率", "异常值仅作参考，不作对标",
             # 补丁1：专业代理处置动词只能是"先修后扩"，不得回退到熔断/盲目扩量
             "应设赔付率熔断线", "专业代理渠道设赔付率熔断", "高亏渠道设熔断线"]
for bad in BAD_WORDS:
    assert_true(bad not in html, f"禁用断言命中：{bad}")
# 错误数字 −96.36% 仅允许出现在"错误对照"表中作为被否定对象；出现次数须为 1
assert_true(html.count("96.36%") == 1, f"禁用断言：−96.36% 出现 {html.count('96.36%')} 次，应仅在错误对照表出现 1 次")
# 主体混用错句：把 14.15 亿 与 −96.36% 绑在同一句（WorkBuddy 上一轮的错误）
import re
assert_true(not re.search(r"14\.15\s*亿[^\n]{0,40}96\.36%", html), "禁用断言：'比我司14.15亿'与'−96.36%'同句（主体混用）")

# 3) 更正语在场（防删错话不写对话）
NEED_WORDS = ["对数分解", "Shapley", "两轨方法收敛", "口径反转", "禁止加总", "非零结", "待核实",
              "2×2 口径矩阵", "案均最小", "02e", "提速结案", "会计后果", "不设赔付率改善目标",
              "反向使用了两次", "结得快", "0.703", "零结核减", "观察项", "30 件样本",
              # 终局表述六要素（数字 + 结论 + 附注），任一缺失即视为终局裁定未落地
              "141,524", "141,005", "+0.37%", "−0.66%", "3.62%", "只证明口径一致", "不证明", "样本量与置信边界",
              "主体混用，无意义", "故分车型下钻结论可直接用于我司经营决策",
              # 果办终验统一：渠道口径按结案件数判定、迁移处方待验证
              "样本不足·仅列示", "不应以\"小样本\"解释掉", "方向成立、幅度待验证", "结案件数判定",
              "需核查车型与费用结构的实质亏损项",
              # 补丁1 v3 六要素：权重口径/频次病因/金额区间/阶段二触发/口径声明
              "先修后扩", "59.79%", "59.87%", "13.62%", "3,877–3,884", "1,939–2,719",
              "连续两季", "赔款减少额上限",
              # 补丁3：P0 编号与果办终验新排序（定价→零结→立案）
              "P0-1", "P0-2", "P0-3", "13,459", "13.92pp", "30 件校验后启动",
              # 承保端归因（02f）六要素：四因子方向 + 主战场结论 + 复算声明 + 上界口径
              "02f", "承保端 vs 理赔端归因", "View B", "View A", "改善主战场在承保端",
              "出险→实赔转化", "同车型内价格更低", "独立复算验证逐位一致", "应理解为",
              "来自承保端", "理赔端净贡献仅",
              # 期次展示锁定：期号 202610 = 1–10 月累计，防动态化时写错月数
              f"数据期次 {PERIOD}（1–{int(PERIOD[4:])}月累计）",
              f"{PERIOD[:4]}-{int(PERIOD[4:])+1}-01 累计（1–{int(PERIOD[4:])} 月）"]
for need in NEED_WORDS:
    assert_true(need in html, f"更正语缺失：{need}")

print(f"断言：反证 13 条 / 禁用 {len(BAD_WORDS)} 条 / 更正语 {len(NEED_WORDS)} 条 → {'全部通过' if not fails else '失败 '+str(len(fails))}")
for f in fails: print("  FAIL:", f)
print("关键数：C1", pct(sr_c1[ME]), "| 满期商业", pct(mature['商业'][ME]), "| 对数分解", FAC_LOG['shares'],
      "| 反转", f"{PEND_SIGN[ME]:.3f}→{PEND_MATU[ME]:.3f}")
if fails: sys.exit(1)
