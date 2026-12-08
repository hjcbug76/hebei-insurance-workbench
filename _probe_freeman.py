# AI生成
# -*- coding: utf-8 -*-
"""探测 freeman 两页的数值承载形态（决定能否安全缩放）"""
import io
import os
import re

ROOT = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(ROOT, "output", "202610")
out = []

for rel in ("branch/freeman/河北财险单月全览_202610.html", "branch/freeman/三险县区查询_202610.html"):
    p = os.path.join(SRC, rel.replace("/", os.sep))
    s = io.open(p, encoding="utf-8", errors="replace").read()
    out.append("=" * 70)
    out.append("FILE %s" % rel)
    for kw in ("window.", "const ", "var ", "JSON.parse", "premium", "insure", "value", "data"):
        out.append("  %-14s count=%d" % (kw, s.count(kw)))
    # 找 "保费" 附近上下文
    for m in list(re.finditer("保费", s))[:3]:
        st = max(0, m.start() - 200)
        out.append("  [保费上下文] ...%s..." % s[st:m.start() + 200].replace("\n", " "))
    # 找第一个长数字序列的上下文（判断是否有裸数字数组）
    nums = list(re.finditer(r"\d{4,}\.\d{2}", s))
    out.append("  4位以上带两位小数数字个数=%d" % len(nums))
    for m in nums[:3]:
        st = max(0, m.start() - 120)
        out.append("  [数字上下文] ...%s..." % s[st:m.start() + 60].replace("\n", " "))

io.open(os.path.join(ROOT, "_probe_freeman.txt"), "w", encoding="utf-8").write("\n".join(out))
print("OK")