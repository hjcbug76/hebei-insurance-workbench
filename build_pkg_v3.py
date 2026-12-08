# AI生成
# -*- coding: utf-8 -*-
"""v3：在数据层脱敏 freeman（只缩保费、不动比率），并补全页脚改写
产出 full_excel / demo / single 三套 + zip
"""
import base64
import io
import json
import os
import re
import shutil
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "output", "202610")
OUT = os.path.join(ROOT, "cloudbase_upload")
FULLX = os.path.join(OUT, "full_excel")
DEMO = os.path.join(OUT, "demo")
SINGLE = os.path.join(OUT, "single")
LOG = []
K = 0.37
CHK = {"scaled": 0, "scale_samples": [], "data_json": [], "name": {}}


def log(s):
    LOG.append(s)


PAGE_MAP = {
    "branch/freeman/河北财险单月全览_202610.html": "branch/freeman/overview_202610.html",
    "branch/freeman/三险县区查询_202610.html": "branch/freeman/county_query_202610.html",
    "underwriting/车险承保深度分析报告_手机版.html": "underwriting/underwriting_mobile_202610.html",
    "claims/车险理赔专项分析报告_手机版.html": "claims/claims_mobile_202610.html",
}
EXTRA_MAP = {
    "underwriting/车险承保深度分析报告.html": "underwriting/underwriting_202610.html",
    "underwriting/车险承保深度分析报告.xlsx": "underwriting/underwriting_202610.xlsx",
    "claims/车险理赔专项分析报告.html": "claims/claims_202610.html",
    "claims/车险理赔专项分析明细.xlsx": "claims/claims_detail_202610.xlsx",
    "branch/c1/202610_安责险专题分析.html": "branch/c1/az_special_202610.html",
    "branch/c1/202610_安责险专题分析.xlsx": "branch/c1/az_special_202610.xlsx",
    "branch/c1/202610_地市三险对比分析.xlsx": "branch/c1/city_three_202610.xlsx",
    "branch/c1/202610_大类_子项差异核对.xlsx": "branch/c1/category_diff_202610.xlsx",
    "branch/c1/202610_非农非车子险种竞争分析.xlsx": "branch/c1/noncar_compete_202610.xlsx",
    "branch/c3/202610_县支市场竞争分析.html": "branch/c3/county_market_202610.html",
    "branch/c3/202610_县支市场竞争分析.xlsx": "branch/c3/county_market_202610.xlsx",
    "branch/c3/202610_地市三险对比分析.xlsx": "branch/c3/city_three_202610.xlsx",
}
CSV_MAP = [
    ("branch/c1/分表", "branch/c1/split", [
        ("00_0_说明.csv", "c1_00_note.csv"), ("01_1_三险总览.csv", "c1_01_three_overview.csv"),
        ("02_2_地市份额矩阵.csv", "c1_02_city_share.csv"), ("03_3_车险地市.csv", "c1_03_car_city.csv"),
        ("04_4_农险地市.csv", "c1_04_agri_city.csv"), ("05_5_非农非车险地市.csv", "c1_05_noncar_city.csv"),
        ("06_6_地市对手对比.csv", "c1_06_peer_compare.csv"), ("07_7_强弱项诊断.csv", "c1_07_diag.csv")]),
    ("branch/c3/分表", "branch/c3/split", [
        ("00_0_说明.csv", "c3_00_note.csv"), ("01_1_地市份额矩阵.csv", "c3_01_city_share.csv"),
        ("02_2_车险地市.csv", "c3_02_car_city.csv"), ("03_3_农险地市.csv", "c3_03_agri_city.csv"),
        ("04_4_非农非车险地市.csv", "c3_04_noncar_city.csv"), ("05_5_地市对手对比.csv", "c3_05_peer_compare.csv"),
        ("06_6_强弱项诊断.csv", "c3_06_diag.csv")]),
]

NAME_MAP = [("中国人寿财产保险股份有限公司", "某财产保险公司"), ("国寿财险", "我司")]
MONEY_RE = re.compile(r'([\d,]+(?:\.\d+)?)(\s*)(万元|亿元|万|亿)')

DEMO_BAR = (
    '<style id="demo-bar">'
    'body::after{content:"演示版 · 金额已按比例缩放，仅用于展示结构";position:fixed;left:0;right:0;bottom:0;'
    'z-index:99999;background:rgba(184,134,11,.94);color:#fff;font:12px/24px "Microsoft YaHei",sans-serif;text-align:center}'
    'body{padding-bottom:24px!important}</style>'
)


def apply_footer(s, demo=False):
    pairs = [
        ("单机离线，数据仅存本机", "内部资料·请勿外传"),
        ("数据仅存本机，不联网上传", "内部资料·请勿外传"),
        ("单机离线", "内部资料"),
        ("数据仅存本机", "内部资料·请勿外传"),
        ("不联网上传", "请勿外传"),
        ("本机离线", "演示数据" if demo else "内部资料"),
        ("数据不离开本机", "数据仅限内部使用"),
        ("本地离线生成于", "生成于"),
        ("我司（我司）", "我司"),
    ]
    for a, b in pairs:
        s = s.replace(a, b)
    return s


def apply_names(s):
    for a, b in NAME_MAP:
        c = s.count(a)
        if c:
            CHK["name"][a] = CHK["name"].get(a, 0) + c
            s = s.replace(a, b)
    return s


def apply_money(s):
    def repl(m):
        raw = m.group(1)
        num = float(raw.replace(",", ""))
        dec = len(raw.split(".")[1]) if "." in raw else 0
        v = num * K
        out = ("{:,.%df}" % dec).format(v) if dec else "{:,.0f}".format(v)
        CHK["scaled"] += 1
        if len(CHK["scale_samples"]) < 4:
            CHK["scale_samples"].append("%s%s->%s%s" % (raw, m.group(3), out, m.group(3)))
        return out + m.group(2) + m.group(3)

    return MONEY_RE.sub(repl, s)


def extract_balanced(text, start):
    depth = 0
    ins = False
    esc = False
    for j in range(start, len(text)):
        ch = text[j]
        if ins:
            if esc:
                esc = False
            elif ch == "\\":
                esc = True
            elif ch == '"':
                ins = False
            continue
        if ch == '"':
            ins = True
        elif ch in "{[":
            depth += 1
        elif ch in "}]":
            depth -= 1
            if depth == 0:
                return text[start:j + 1]
    return None


def should_scale(path):
    for p in ("/pc/cur/", "/pc/acc/", "/cc/cur/", "/cc/acc/", "/vals"):
        if path.startswith(p):
            return True
    return path.startswith("/stats/") and path.endswith(("/t", "/m"))


def scale_obj(o, path=""):
    if isinstance(o, dict):
        return {k: scale_obj(v, path + "/" + str(k)) for k, v in o.items()}
    if isinstance(o, list):
        return [scale_obj(v, path + "[]") for v in o]
    if isinstance(o, float) and should_scale(path):
        return round(o * K, 2)
    return o


def reduce_freeman(html, tag):
    m = re.search(r'\bD\s*=\s*\{', html)
    if not m:
        CHK["data_json"].append("%s: 未找到 D" % tag)
        return html
    start = html.index("{", m.start())
    frag = extract_balanced(html, start)
    if not frag:
        CHK["data_json"].append("%s: 括号配对失败" % tag)
        return html
    try:
        obj = json.loads(frag)
    except Exception as e:
        CHK["data_json"].append("%s: JSON 失败 %s" % (tag, e))
        return html
    before = obj["pc"]["cur"]["all"][0]
    before_share = obj["stats"]["all|2"]["s"]
    obj = scale_obj(obj, "")
    after = obj["pc"]["cur"]["all"][0]
    after_share = obj["stats"]["all|2"]["s"]
    new = json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
    CHK["data_json"].append("%s: OK 首值 %.2f->%.2f 份额 %.2f->%.2f 片段 %d->%d" % (
        tag, before, after, before_share, after_share, len(frag), len(new)))
    return html[:start] + new + html[start + len(frag):]


def inject_bar(s):
    if "</head>" in s:
        return s.replace("</head>", DEMO_BAR + "</head>", 1)
    i = s.find("<body")
    return (s[:i] + DEMO_BAR + s[i:]) if i > 0 else DEMO_BAR + s


def write(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    io.open(path, "w", encoding="utf-8", newline="").write(text)


def build_shell(shell, out_index, demo=False):
    for old, new in PAGE_MAP.items():
        n = shell.count(old)
        if n != 1:
            raise SystemExit("引用命中异常 %s=%d" % (old, n))
        shell = shell.replace(old, new)
    write(out_index, apply_footer(shell, demo))


for d in (FULLX, DEMO, SINGLE):
    if os.path.isdir(d):
        shutil.rmtree(d)
    os.makedirs(d)

shell = io.open(os.path.join(SRC, "工作台.html"), encoding="utf-8", errors="replace").read()

# ---------- full_excel ----------
log("=== full_excel ===")
build_shell(shell, os.path.join(FULLX, "index.html"), demo=False)
for old, new in PAGE_MAP.items():
    t = io.open(os.path.join(SRC, old.replace("/", os.sep)), encoding="utf-8", errors="replace").read()
    write(os.path.join(FULLX, new.replace("/", os.sep)), apply_footer(t, False))
for old, new in EXTRA_MAP.items():
    src = os.path.join(SRC, old.replace("/", os.sep))
    if os.path.exists(src):
        dst = os.path.join(FULLX, new.replace("/", os.sep))
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        if new.lower().endswith(".html"):
            write(dst, apply_footer(io.open(src, encoding="utf-8", errors="replace").read(), False))
        else:
            shutil.copy2(src, dst)
for sub, ddir, mapping in CSV_MAP:
    for cn, en in mapping:
        src = os.path.join(SRC, sub.replace("/", os.sep), cn)
        if os.path.exists(src):
            dst = os.path.join(FULLX, ddir.replace("/", os.sep), en)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy2(src, dst)
log("  文件数=%d" % sum(len(f) for _1, _2, f in os.walk(FULLX)))

# ---------- demo ----------
log("")
log("=== demo（数据层脱敏）===")
build_shell(shell, os.path.join(DEMO, "index.html"), demo=True)

for rel, new in (("branch/freeman/河北财险单月全览_202610.html", "branch/freeman/overview_202610.html"),
                 ("branch/freeman/三险县区查询_202610.html", "branch/freeman/county_query_202610.html")):
    t = io.open(os.path.join(SRC, rel.replace("/", os.sep)), encoding="utf-8", errors="replace").read()
    t = reduce_freeman(t, new.split("/")[-1])
    t = apply_footer(apply_names(t), True)
    write(os.path.join(DEMO, new.replace("/", os.sep)), inject_bar(t))

t = io.open(os.path.join(SRC, "underwriting", "车险承保深度分析报告_手机版.html"), encoding="utf-8", errors="replace").read()
write(os.path.join(DEMO, "underwriting", "underwriting_mobile_202610.html"),
      inject_bar(apply_footer(apply_money(apply_names(t)), True)))

t = io.open(os.path.join(SRC, "claims", "车险理赔专项分析报告_手机版.html"), encoding="utf-8", errors="replace").read()
write(os.path.join(DEMO, "claims", "claims_mobile_202610.html"),
      inject_bar(apply_footer(apply_names(t), True)))

# ---------- single ----------
log("")
log("=== single ===")
s1 = io.open(os.path.join(SRC, "工作台_单文件版.html"), encoding="utf-8", errors="replace").read()
B64_RE = re.compile(r'[A-Za-z0-9+/=]{5000,}')
stat = {"ok": 0, "changed": 0, "fail": 0}


def b64_repl(m):
    raw = m.group(0)
    try:
        txt = base64.b64decode(raw).decode("utf-8")
    except Exception:
        stat["fail"] += 1
        return raw
    stat["ok"] += 1
    new = apply_footer(txt, False)
    if new != txt:
        stat["changed"] += 1
        return base64.b64encode(new.encode("utf-8")).decode("ascii")
    return raw


s1 = apply_footer(B64_RE.sub(b64_repl, s1), False)
write(os.path.join(SINGLE, "index.html"), s1)
log("  base64 解码=%d 改动=%d 失败=%d" % (stat["ok"], stat["changed"], stat["fail"]))

# ---------- 校验 ----------
log("")
log("=== 校验 ===")
log("  金额缩放(承保页)=%d  %s" % (CHK["scaled"], CHK["scale_samples"]))
log("  名称替换=%s" % CHK["name"])
for x in CHK["data_json"]:
    log("  数据体 %s" % x)

for tag, base in (("full_excel", FULLX), ("demo", DEMO), ("single", SINGLE)):
    for dirpath, _d, files in os.walk(base):
        for f in files:
            if not f.lower().endswith(".html"):
                continue
            p = os.path.join(dirpath, f)
            t = io.open(p, encoding="utf-8", errors="replace").read()
            a, b = t.count("国寿"), t.count("本机")
            if a or b:
                log("  [残留] %-11s %-46s 国寿=%d 本机=%d" % (tag, os.path.relpath(p, base).replace(os.sep, "/"), a, b))

bad = 0
for base, tag in ((DEMO, "demo"), (FULLX, "full_excel")):
    for dirpath, _d, files in os.walk(base):
        for f in files:
            if not f.lower().endswith(".html"):
                continue
            p = os.path.join(dirpath, f)
            t = io.open(p, encoding="utf-8", errors="replace").read()
            for r in set(re.findall(r'(?:data-src|src|href)\s*=\s*["\']([^"\']+)["\']', t)):
                if r.startswith(("http://", "https://", "//", "data:", "#", "javascript:", "mailto:")):
                    continue
                if not os.path.exists(os.path.normpath(os.path.join(dirpath, r.split("?")[0].split("#")[0]))):
                    bad += 1
                    log("  [%s 缺失] %s -> %s" % (tag, os.path.relpath(p, base), r))
log("  死链合计=%d" % bad)


def make_zip(base, zp):
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        for dirpath, _d, files in os.walk(base):
            for f in sorted(files):
                p = os.path.join(dirpath, f)
                z.write(p, os.path.relpath(p, base).replace(os.sep, "/"))
    log("  [zip] %-26s %.1f KB" % (os.path.basename(zp), os.path.getsize(zp) / 1024.0))


log("")
log("=== 打包 ===")
make_zip(FULLX, os.path.join(OUT, "upload_full_excel.zip"))
make_zip(DEMO, os.path.join(OUT, "upload_demo.zip"))
make_zip(SINGLE, os.path.join(OUT, "upload_single.zip"))

log("")
log("=== 大小 ===")
for tag, base in (("full_excel", FULLX), ("demo", DEMO), ("single", SINGLE)):
    tot = 0
    cnt = 0
    for dirpath, _d, files in os.walk(base):
        for f in files:
            tot += os.path.getsize(os.path.join(dirpath, f))
            cnt += 1
    log("  %-11s 文件数=%3d 合计=%8.1f KB" % (tag, cnt, tot / 1024.0))

io.open(os.path.join(ROOT, "_build_v3_report.txt"), "w", encoding="utf-8").write("\n".join(LOG))
print("OK")