# -*- coding: utf-8 -*-
"""一键打包 EXE（PyInstaller onefile）。

产物：release/车险承保理赔分析器.exe（v4.0，承保 + 理赔双报告）
     同内容英文副本 AutoInsuranceAnalyzer_v4.exe
     旧版 release/车险承保分析器_月度版.exe（v3.1）不覆盖，保留作回退。
内嵌：web/index.html 前端 + input/样例 + schemas/（三险规则）。
依赖：承保链 + 理赔链（claims_* / residual_split / coverage_audit / caliber_check）。
注：地市三险是另一个独立 EXE（财险地市三险分析器.exe），不在此包内。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
BUILD = os.path.join(ROOT, "build")
DIST = os.path.join(ROOT, "dist")
RELEASE = os.path.join(ROOT, "release")
NAME = "车险承保理赔分析器"
EN_NAME = "AutoInsuranceAnalyzer_v4"
SPEC = os.path.join(ROOT, f"{NAME}.spec")


def main():
    os.makedirs(RELEASE, exist_ok=True)
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--console",
        "--name", NAME,
        "--distpath", DIST, "--workpath", BUILD, "--specpath", ROOT,
        "--add-data", os.path.join(ROOT, "web") + os.pathsep + "web",
        "--add-data", os.path.join(ROOT, "input") + os.pathsep + "input",
        "--add-data", os.path.join(ROOT, "schemas") + os.pathsep + "schemas",
        "--hidden-import", "openpyxl",
        "--hidden-import", "pandas",
        "--hidden-import", "numpy",
        "--hidden-import", "flask",
        "--hidden-import", "werkzeug",
        "--hidden-import", "claims_data",
        "--hidden-import", "claims_drivers",
        "--hidden-import", "claims_report",
        "--hidden-import", "residual_split",
        "--hidden-import", "coverage_audit",
        "--hidden-import", "caliber_check",
        "--hidden-import", "data_context",
        os.path.join(ROOT, "main.py"),
    ]
    print("打包命令：\n" + " ".join(cmd))
    rc = subprocess.call(cmd, cwd=ROOT)
    if rc != 0:
        print("打包失败，返回码", rc)
        return rc

    src = os.path.join(DIST, NAME + ".exe")
    if not os.path.exists(src):
        # PyInstaller 对中文名可能做转义，找 dist 下唯一 exe
        exes = [f for f in os.listdir(DIST) if f.lower().endswith(".exe")]
        if not exes:
            print("未找到产物 EXE")
            return 1
        src = os.path.join(DIST, exes[0])

    dst = os.path.join(RELEASE, NAME + ".exe")
    shutil.copy2(src, dst)
    shutil.copy2(src, os.path.join(RELEASE, EN_NAME + ".exe"))
    print("\n完成（v4.0：承保 + 理赔双报告；旧版 EXE 未改动）：")
    print("  " + dst, os.path.getsize(dst), "bytes")
    print("  " + os.path.join(RELEASE, EN_NAME + ".exe"))
    return 0


if __name__ == "__main__":
    sys.exit(main())
