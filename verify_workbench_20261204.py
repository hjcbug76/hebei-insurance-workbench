# AI生成
# -*- coding: utf-8 -*-
"""工作台壳重建 · 五项校验门（2026-12-04）。

G1 路径门   : 理赔入口指向 12/3 双轨协同版，旧 11/23 报告路径零命中
G2 内嵌门   : 单文件版（保护版+明文版）payload 解码后与源报告逐字节一致（MD5）
G3 未动门   : 承保 / 行业总览 / 县支 三项内嵌内容与各自源文件一致（未被误改）
G4 只读门   : 报告正文 MD5 保持 17:29 值；承保侧文件时间戳未变
G5 结构门   : 4 导航 / 4 卡片 / 4 subbar / payload 4 键；两个版本的脚本通过 node 语法检查
"""
from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "output", "202610")
NEW_REPORT = "claims/车险理赔深入分析_双轨协同版_202610.html"
OLD_REPORT = "claims/车险理赔专项分析报告_手机版.html"
# 2026-12-04 17:4x 同轮刷新：报告新增 02f「承保端 vs 理赔端归因」章（四因子 LMDI），
# 两版由 build_claims_versions.py 同源重渲染，旧 11:21 基线已失效。
# 规则不变：以后每次重渲染报告，必须在同一轮内先改本常量与 EXPECTED_SIZE，再重建壳、再跑 G1–G5。
EXPECT_REPORT_MD5 = "9340C55152A2635BAD935E0C14A30EA0"
EXPECTED_SIZE = 67164
# 三个不应变动模块的源文件（相对 output/202610）
STABLE = {
    "branch/freeman/河北财险单月全览_202610.html": None,
    "branch/freeman/三险县区查询_202610.html": "DBAA80C174F651EF322314691B9FF4C6",
    "underwriting/车险承保深度分析报告_手机版.html": None,
}

results: list[tuple[str, bool, str]] = []


def add(gate, ok, detail):
    results.append((gate, ok, detail))


def md5_bytes(b: bytes) -> str:
    return hashlib.md5(b).hexdigest().upper()


def md5_file(p: str) -> str:
    with open(p, "rb") as f:
        return md5_bytes(f.read())


def read(p):
    with open(p, encoding="utf-8") as f:
        return f.read()


def payload_of(html: str) -> dict | None:
    m = re.search(r"<script type='application/json' id='wb-payload'>(.*?)</script>", html, re.S)
    if not m:
        return None
    return json.loads(m.group(1))


def scripts_of(html: str) -> list[str]:
    return [s for s in re.findall(r"<script>(.*?)</script>", html, re.S)]


def main():
    files = {
        "plain": os.path.join(OUT, "工作台_明文版.html"),
        "guard": os.path.join(OUT, "工作台.html"),
        "single_plain": os.path.join(OUT, "工作台_单文件版_明文版.html"),
        "single_guard": os.path.join(OUT, "工作台_单文件版.html"),
    }
    for k, p in files.items():
        if not os.path.exists(p):
            add("G0", False, f"缺文件 {k}: {p}")
            return report()

    # ---------- G1 路径门 ----------
    d1 = []
    ok1 = True
    for k in ("plain", "guard", "single_plain", "single_guard"):
        h = read(files[k])
        hit_new = f'data-src="{NEW_REPORT}"' in h or f'"{NEW_REPORT}"' in h
        hit_old = OLD_REPORT in h
        ok1 &= hit_new and not hit_old
        d1.append(f"{k}:新={hit_new}/旧={hit_old}")
    add("G1 路径门", ok1, "；".join(d1))

    # ---------- G2 内嵌门 ----------
    src_md5 = md5_file(os.path.join(OUT, NEW_REPORT))
    d2 = [f"源报告={src_md5}"]
    ok2 = src_md5 == EXPECT_REPORT_MD5
    d2.append("源报告=17:29值" if ok2 else "源报告MD5已偏离17:29值")
    for k in ("single_plain", "single_guard"):
        pl = payload_of(read(files[k]))
        if not pl:
            ok2 = False
            d2.append(f"{k}:无payload")
            continue
        if NEW_REPORT not in pl:
            ok2 = False
            d2.append(f"{k}:缺新报告键")
            continue
        emb = md5_bytes(base64.b64decode(pl[NEW_REPORT]))
        ok2 &= emb == src_md5
        d2.append(f"{k}:内嵌={emb}")
        if OLD_REPORT in pl:
            ok2 = False
            d2.append(f"{k}:仍内嵌旧报告")
    add("G2 内嵌门", ok2, "；".join(d2))

    # ---------- G3 未动门 ----------
    d3 = []
    ok3 = True
    for rel, want in STABLE.items():
        p = os.path.join(OUT, rel)
        cur = md5_file(p)
        good = (want is None) or (cur == want)
        ok3 &= good
        d3.append(f"{os.path.basename(rel)}={cur}" + ("" if good else f"(期望{want})"))
    # 内嵌内容与源一致
    for k in ("single_plain", "single_guard"):
        pl = payload_of(read(files[k]))
        for rel in STABLE:
            if not pl or rel not in pl:
                ok3 = False
                d3.append(f"{k}:{os.path.basename(rel)}缺键")
                continue
            if md5_bytes(base64.b64decode(pl[rel])) != md5_file(os.path.join(OUT, rel)):
                ok3 = False
                d3.append(f"{k}:{os.path.basename(rel)}内嵌≠源")
    add("G3 未动门", ok3, "；".join(d3))

    # ---------- G4 只读门 ----------
    rep = os.path.join(OUT, NEW_REPORT)
    rep_md5 = md5_file(rep)
    rep_size = os.path.getsize(rep)
    rep_mtime = os.path.getmtime(rep)
    import datetime
    mt = datetime.datetime.fromtimestamp(rep_mtime).strftime("%Y-%m-%d %H:%M:%S")
    ok4 = rep_md5 == EXPECT_REPORT_MD5 and rep_size == EXPECTED_SIZE
    uw = os.path.join(OUT, "underwriting/车险承保深度分析报告_手机版.html")
    uw_mtime = datetime.datetime.fromtimestamp(os.path.getmtime(uw)).strftime("%Y-%m-%d %H:%M:%S")
    ok4 &= uw_mtime.startswith("2026-11-23")
    add("G4 只读门", ok4,
        f"报告 {rep_md5}/{rep_size}B/{mt}；承保侧最后修改 {uw_mtime}（应仍为11-23）")

    # ---------- G5 结构门 ----------
    d5 = []
    ok5 = True
    for k in ("plain", "guard", "single_plain", "single_guard"):
        h = read(files[k])
        # 导航 = 首页 + 四模块 = 5 个按钮；按 data-mod 精确统计，避免 class 名包含关系误计
        mods = re.findall(r'class="nv[^"]*" data-mod="([a-z]+)"', h)
        cards = h.count('class="card"')
        subbars = h.count('class="subbar"')
        good = (mods == ["home", "ind", "cty", "uw", "cl"] and cards == 4 and subbars == 4)
        ok5 &= good
        d5.append(f"{k}:nav={len(mods)}{mods}/card={cards}/subbar={subbars}")
    # 脚本语法检查
    for k in ("plain", "guard"):
        js = scripts_of(read(files[k]))
        if len(js) != 1:
            ok5 = False
            d5.append(f"{k}:script段数={len(js)}")
            continue
        tmp = os.path.join(ROOT, f"_check_{k}.js")
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(js[0])
        r = subprocess.run(["node", "--check", tmp], capture_output=True, text=True)
        os.remove(tmp)
        ok5 &= r.returncode == 0
        d5.append(f"{k}:node --check {'OK' if r.returncode==0 else 'FAIL ' + r.stderr.strip()[:120]}")
    # 单文件版 payload 键数
    for k in ("single_plain", "single_guard"):
        pl = payload_of(read(files[k]))
        n = len(pl) if pl else 0
        ok5 &= n == 4
        d5.append(f"{k}:payload键={n}")
    add("G5 结构门", ok5, "；".join(d5))

    return report()


def report():
    print("=" * 78)
    print("工作台壳重建 · 五项校验门")
    print("=" * 78)
    allok = True
    for gate, ok, detail in results:
        allok &= ok
        print(f"[{'PASS' if ok else 'FAIL'}] {gate}")
        for seg in detail.split("；"):
            print(f"       · {seg}")
    print("=" * 78)
    print(f"结论：{'全部通过，可交付' if allok else '有门未过，须处理后再交付'}")
    print("=" * 78)
    return 0 if allok else 1


if __name__ == "__main__":
    sys.exit(main())