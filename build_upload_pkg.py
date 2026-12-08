# AI生成
# -*- coding: utf-8 -*-
"""生成 CloudBase 静态托管上传包（single / full 两套 + zip）。
只读 output/202610，写入 cloudbase_upload/，不改动原报告。
"""
import io
import os
import re
import shutil
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "output", "202610")
OUT = os.path.join(ROOT, "cloudbase_upload")
SINGLE = os.path.join(OUT, "single")
FULL = os.path.join(OUT, "full")

# 中文文件名 -> 英文文件名（只改文件名，目录层级保持）
MAP = {
    "branch/freeman/河北财险单月全览_202610.html": "branch/freeman/overview_202610.html",
    "branch/freeman/三险县区查询_202610.html": "branch/freeman/county_query_202610.html",
    "underwriting/车险承保深度分析报告_手机版.html": "underwriting/underwriting_mobile_202610.html",
    "claims/车险理赔专项分析报告_手机版.html": "claims/claims_mobile_202610.html",
}

report = []


def log(s):
    report.append(s)


# 清理旧产物
for d in (SINGLE, FULL):
    if os.path.isdir(d):
        shutil.rmtree(d)
    os.makedirs(d)

# ---------- 1. single 版：单文件内嵌，改名 index.html ----------
single_src = os.path.join(SRC, "工作台_单文件版.html")
shutil.copy2(single_src, os.path.join(SINGLE, "index.html"))
log("[single] 工作台_单文件版.html -> index.html  %.1f KB" % (os.path.getsize(single_src) / 1024.0))

# 检查单文件版是否残留外部资源依赖
s_html = io.open(os.path.join(SINGLE, "index.html"), encoding="utf-8", errors="replace").read()
ext = re.findall(r'(?:src|href)\s*=\s*["\'](https?://[^"\']+)', s_html)
log("[single] 外部 http 资源引用数 = %d %s" % (len(ext), ext[:3]))

# ---------- 2. full 版：外壳 + 4 个子报告，改英文名 ----------
shell_src = os.path.join(SRC, "工作台.html")
shell = io.open(shell_src, encoding="utf-8", errors="replace").read()

for old, new in MAP.items():
    n = shell.count(old)
    log("[full] 替换引用 %s -> %s  命中 %d 处" % (old, new, n))
    if n != 1:
        raise SystemExit("引用命中数异常，停止：%s = %d" % (old, n))
    shell = shell.replace(old, new)

io.open(os.path.join(FULL, "index.html"), "w", encoding="utf-8", newline="").write(shell)
log("[full] 工作台.html -> index.html  %.1f KB" % (os.path.getsize(os.path.join(FULL, "index.html")) / 1024.0))

for old, new in MAP.items():
    src = os.path.join(SRC, old.replace("/", os.sep))
    dst = os.path.join(FULL, new.replace("/", os.sep))
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copy2(src, dst)
    log("[full] %s -> %s  %.1f KB" % (old, new, os.path.getsize(dst) / 1024.0))

# ---------- 3. 死链校验（full 全部 html） ----------
log("")
log("=== 死链校验 ===")
bad = 0
for dirpath, _dirnames, filenames in os.walk(FULL):
    for fn in filenames:
        if not fn.lower().endswith(".html"):
            continue
        p = os.path.join(dirpath, fn)
        txt = io.open(p, encoding="utf-8", errors="replace").read()
        refs = set(re.findall(r'(?:data-src|src|href)\s*=\s*["\']([^"\']+)["\']', txt))
        rel = os.path.relpath(p, FULL)
        for r in refs:
            if r.startswith(("http://", "https://", "//", "data:", "#", "javascript:", "mailto:")):
                continue
            target = os.path.normpath(os.path.join(dirpath, r.split("?")[0].split("#")[0]))
            if not os.path.exists(target):
                bad += 1
                log("  [缺失] %s  ->  %s" % (rel, r))
log("  缺失引用总数 = %d" % bad)

# ---------- 4. zip ----------
def make_zip(base, zip_path):
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for dirpath, _d, files in os.walk(base):
            for f in sorted(files):
                p = os.path.join(dirpath, f)
                arc = os.path.relpath(p, base).replace(os.sep, "/")
                z.write(p, arc)
    log("[zip] %s  %.1f KB" % (os.path.basename(zip_path), os.path.getsize(zip_path) / 1024.0))


log("")
log("=== 打包 ===")
make_zip(SINGLE, os.path.join(OUT, "upload_single.zip"))
make_zip(FULL, os.path.join(OUT, "upload_full.zip"))

# ---------- 5. 清单 ----------
log("")
log("=== 包内清单 ===")
for base, tag in ((SINGLE, "single"), (FULL, "full")):
    for dirpath, _d, files in os.walk(base):
        for f in sorted(files):
            p = os.path.join(dirpath, f)
            log("  %-6s %-46s %8.1f KB" % (tag, os.path.relpath(p, base).replace(os.sep, "/"), os.path.getsize(p) / 1024.0))

# 检查包内是否混入禁止类型
for base in (SINGLE, FULL):
    for dirpath, _d, files in os.walk(base):
        for f in files:
            if f.lower().endswith((".xlsx", ".xls", ".zip", ".log", ".bat", ".py", ".json")):
                log("  [警告] 混入非静态文件: %s" % os.path.join(dirpath, f))

io.open(os.path.join(ROOT, "_build_pkg_report.txt"), "w", encoding="utf-8").write("\n".join(report))
print("OK -> cloudbase_upload")