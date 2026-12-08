# AI生成
# -*- coding: utf-8 -*-
"""v2 上传包：①标准完整包(含Excel/专题) ②脱敏演示包 ③重建单文件包(改页脚)
只读 output/202610，写入 cloudbase_upload/，不改动原报告。
"""
import base64
import io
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


def log(s):
    LOG.append(s)


# 主页面文件名映射（4 个被工作台引用的页面）
PAGE_MAP = {
    "branch/freeman/河北财险单月全览_202610.html": "branch/freeman/overview_202610.html",
    "branch/freeman/三险县区查询_202610.html": "branch/freeman/county_query_202610.html",
    "underwriting/车险承保深度分析报告_手机版.html": "underwriting/underwriting_mobile_202610.html",
    "claims/车险理赔专项分析报告_手机版.html": "claims/claims_mobile_202610.html",
}

# 附加资料（桌面版 + 专题页 + 明细），中文 -> 英文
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

CSV_C1 = [
    ("00_0_说明.csv", "c1_00_note.csv"),
    ("01_1_三险总览.csv", "c1_01_three_overview.csv"),
    ("02_2_地市份额矩阵.csv", "c1_02_city_share.csv"),
    ("03_3_车险地市.csv", "c1_03_car_city.csv"),
    ("04_4_农险地市.csv", "c1_04_agri_city.csv"),
    ("05_5_非农非车险地市.csv", "c1_05_noncar_city.csv"),
    ("06_6_地市对手对比.csv", "c1_06_peer_compare.csv"),
    ("07_7_强弱项诊断.csv", "c1_07_diag.csv"),
]
CSV_C3 = [
    ("00_0_说明.csv", "c3_00_note.csv"),
    ("01_1_地市份额矩阵.csv", "c3_01_city_share.csv"),
    ("02_2_车险地市.csv", "c3_02_car_city.csv"),
    ("03_3_农险地市.csv", "c3_03_agri_city.csv"),
    ("04_4_非农非车险地市.csv", "c3_04_noncar_city.csv"),
    ("05_5_地市对手对比.csv", "c3_05_peer_compare.csv"),
    ("06_6_强弱项诊断.csv", "c3_06_diag.csv"),
]

# 页脚文案（长串优先）
FOOT_MAP = [
    ("单机离线，数据仅存本机", "内部资料·请勿外传"),
    ("数据仅存本机，不联网上传", "内部资料·请勿外传"),
    ("单机离线", "内部资料"),
    ("数据仅存本机", "内部资料·请勿外传"),
    ("不联网上传", "请勿外传"),
]

# 名称脱敏（长串优先）
NAME_MAP = [
    ("中国人寿财产保险股份有限公司", "某财产保险公司"),
    ("国寿财险", "我司"),
]

MONEY_RE = re.compile(r'([\d,]+(?:\.\d+)?)(\s*)(万元|亿元|万|亿)')
K = 0.37
stats = {"money": 0, "money_samples": [], "name": {}}


def apply_footer(s):
    for old, new in FOOT_MAP:
        s = s.replace(old, new)
    return s


def apply_names(s):
    for old, new in NAME_MAP:
        c = s.count(old)
        if c:
            stats["name"][old] = stats["name"].get(old, 0) + c
            s = s.replace(old, new)
    return s


def apply_money(s):
    def repl(m):
        raw = m.group(1)
        num = float(raw.replace(",", ""))
        dec = len(raw.split(".")[1]) if "." in raw else 0
        v = num * K
        fmt = ("{:,.%df}" % dec) if dec else "{:,.0f}"
        out = fmt.format(v)
        stats["money"] += 1
        if len(stats["money_samples"]) < 5:
            stats["money_samples"].append("%s%s -> %s" % (raw, m.group(3), out))
        return out + m.group(2) + m.group(3)

    return MONEY_RE.sub(repl, s)


MASK = (
    '<style id="demo-mask">'
    'body::before{content:"演示版 · 数值已脱敏，仅用于展示结构";position:fixed;left:0;right:0;top:0;'
    'z-index:99999;background:#B8860B;color:#fff;font:12px/26px "Microsoft YaHei",sans-serif;text-align:center}'
    'body{padding-top:26px!important}'
    'td.n,.kpi .v,.dist .vl{filter:blur(5px)}'
    '</style>'
)


def inject_mask(s):
    if "</head>" in s:
        return s.replace("</head>", MASK + "</head>", 1)
    i = s.find("<body")
    if i > 0:
        return s[:i] + MASK + s[i:]
    return MASK + s


def write(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    io.open(path, "w", encoding="utf-8", newline="").write(text)


def build_shell(shell_text, out_index):
    for old, new in PAGE_MAP.items():
        n = shell_text.count(old)
        if n != 1:
            raise SystemExit("引用命中异常: %s = %d" % (old, n))
        shell_text = shell_text.replace(old, new)
    write(out_index, apply_footer(shell_text))


def copy_page(rel, dst_base, transform=None):
    src = os.path.join(SRC, rel.replace("/", os.sep))
    if not os.path.exists(src):
        log("  [跳过] 源不存在 %s" % rel)
        return
    dst = os.path.join(dst_base, rel.replace("/", os.sep))
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    if transform is None:
        shutil.copy2(src, dst)
    else:
        s = io.open(src, encoding="utf-8", errors="replace").read()
        write(dst, transform(s))


# ================= 1. 标准完整包 =================
for d in (FULLX, DEMO):
    if os.path.isdir(d):
        shutil.rmtree(d)
    os.makedirs(d)

log("=== full_excel 标准完整包 ===")
shell = io.open(os.path.join(SRC, "工作台.html"), encoding="utf-8", errors="replace").read()
# 先按英文名写入外壳（引用映射），页脚改文案
build_shell(shell, os.path.join(FULLX, "index.html"))
for old, new in PAGE_MAP.items():
    src = os.path.join(SRC, old.replace("/", os.sep))
    s = io.open(src, encoding="utf-8", errors="replace").read()
    write(os.path.join(FULLX, new.replace("/", os.sep)), apply_footer(s))
    log("  page %s -> %s" % (old, new))
for old, new in EXTRA_MAP.items():
    src = os.path.join(SRC, old.replace("/", os.sep))
    if not os.path.exists(src):
        log("  [跳过] %s" % old)
        continue
    dst = os.path.join(FULLX, new.replace("/", os.sep))
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(src, dst)
    log("  extra %s -> %s  %.1f KB" % (old, new, os.path.getsize(dst) / 1024.0))
for sub, mapping in (("branch/c1/分表", CSV_C1), ("branch/c3/分表", CSV_C3)):
    for cn, en in mapping:
        src = os.path.join(SRC, sub.replace("/", os.sep), cn)
        if not os.path.exists(src):
            log("  [跳过] %s/%s" % (sub, cn))
            continue
        dst = os.path.join(FULLX, "branch", sub.split("/")[1], "split", en)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        shutil.copy2(src, dst)
log("  CSV 分表已并入 branch/c1/split 与 branch/c3/split")

# ================= 2. 脱敏演示包 =================
log("")
log("=== demo 脱敏演示包 ===")
build_shell(shell, os.path.join(DEMO, "index.html"))

# 承保页：名称 + 金额缩放
src_uw = os.path.join(SRC, "underwriting", "车险承保深度分析报告_手机版.html")
s = io.open(src_uw, encoding="utf-8", errors="replace").read()
write(os.path.join(DEMO, "underwriting", "underwriting_mobile_202610.html"),
      apply_footer(apply_money(apply_names(s))))

# 理赔页：名称
src_cl = os.path.join(SRC, "claims", "车险理赔专项分析报告_手机版.html")
s = io.open(src_cl, encoding="utf-8", errors="replace").read()
write(os.path.join(DEMO, "claims", "claims_mobile_202610.html"),
      apply_footer(apply_names(s)))

# freeman 两页：名称 + 数值遮罩
for rel, new in (("branch/freeman/河北财险单月全览_202610.html", "branch/freeman/overview_202610.html"),
                 ("branch/freeman/三险县区查询_202610.html", "branch/freeman/county_query_202610.html")):
    src = os.path.join(SRC, rel.replace("/", os.sep))
    s = io.open(src, encoding="utf-8", errors="replace").read()
    write(os.path.join(DEMO, new.replace("/", os.sep)), inject_mask(apply_footer(apply_names(s))))

# ================= 3. 重建单文件包（改页脚，含内嵌 base64） =================
log("")
log("=== single 单文件包（页脚改写） ===")
single_src = os.path.join(SRC, "工作台_单文件版.html")
s1 = io.open(single_src, encoding="utf-8", errors="replace").read()
b64_ok = {"ok": 0, "skip": 0, "changed": 0}
B64_RE = re.compile(r'[A-Za-z0-9+/=]{5000,}')


def b64_repl(m):
    raw = m.group(0)
    try:
        txt = base64.b64decode(raw).decode("utf-8")
    except Exception:
        b64_ok["skip"] += 1
        return raw
    b64_ok["ok"] += 1
    new = apply_footer(txt)
    if new == txt:
        return raw
    b64_ok["changed"] += 1
    return base64.b64encode(new.encode("utf-8")).decode("ascii")


s1 = B64_RE.sub(b64_repl, s1)
s1 = apply_footer(s1)
write(os.path.join(SINGLE, "index.html"), s1)
log("  base64 段: 解码成功=%d 跳过=%d 内容改动=%d" % (b64_ok["ok"], b64_ok["skip"], b64_ok["changed"]))
log("  外层文案已改写; 单文件大小 %.1f KB" % (os.path.getsize(os.path.join(SINGLE, "index.html")) / 1024.0))

# ================= 4. 校验 =================
log("")
log("=== 校验 ===")
log("  金额缩放命中=%d 例: %s" % (stats["money"], stats["money_samples"]))
log("  名称替换: %s" % stats["name"])

for tag, base in (("full_excel", FULLX), ("demo", DEMO), ("single", SINGLE)):
    for dirpath, _d, files in os.walk(base):
        for f in files:
            p = os.path.join(dirpath, f)
            rel = os.path.relpath(p, base).replace(os.sep, "/")
            if f.lower().endswith(".html"):
                t = io.open(p, encoding="utf-8", errors="replace").read()
                resid_me = t.count("国寿")
                resid_ji = t.count("本机")
                if resid_me or resid_ji:
                    log("  [残留] %s/%s 国寿=%d 本机=%d" % (tag, rel, resid_me, resid_ji))

bad = 0
for dirpath, _d, files in os.walk(DEMO):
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
                log("  [demo缺失] %s -> %s" % (os.path.relpath(p, DEMO), r))
log("  demo 死链=%d" % bad)

# ================= 5. 打包 =================
def make_zip(base, zp):
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        for dirpath, _d, files in os.walk(base):
            for f in sorted(files):
                p = os.path.join(dirpath, f)
                z.write(p, os.path.relpath(p, base).replace(os.sep, "/"))
    log("  [zip] %-24s %.1f KB" % (os.path.basename(zp), os.path.getsize(zp) / 1024.0))


log("")
log("=== 打包 ===")
make_zip(FULLX, os.path.join(OUT, "upload_full_excel.zip"))
make_zip(DEMO, os.path.join(OUT, "upload_demo.zip"))
make_zip(SINGLE, os.path.join(OUT, "upload_single.zip"))

log("")
log("=== 清单 ===")
for tag, base in (("full_excel", FULLX), ("demo", DEMO), ("single", SINGLE)):
    for dirpath, _d, files in os.walk(base):
        for f in sorted(files):
            p = os.path.join(dirpath, f)
            log("  %-11s %-52s %8.1f KB" % (tag, os.path.relpath(p, base).replace(os.sep, "/"), os.path.getsize(p) / 1024.0))

io.open(os.path.join(ROOT, "_build_v2_report.txt"), "w", encoding="utf-8").write("\n".join(LOG))
print("OK")