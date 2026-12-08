# -*- coding: utf-8 -*-
"""打包三险 EXE v2.3（承保+理赔外的另一大 EXE：行业总览 + 县支分析）。

与 v2.2 的区别：
    - 同时上传 C1 + C3 → 额外生成 freeman 版两个手机版页面；
    - 前端改为 branch_web/index.html；模板随包打进 templates/；
    - 不依赖 PostgreSQL，纯 Excel 直出。

产物：release/财险地市三险分析器.exe（覆盖旧版）
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
CN_NAME = "财险地市三险分析器"

try:
    from branch_analysis.config import APP_VERSION
except Exception:                                         # noqa: BLE001
    APP_VERSION = ""


def _install(src: str, dst: str) -> str:
    try:
        shutil.copy2(src, dst)
        return dst
    except PermissionError:
        pass
    bak = dst + ".old"
    if os.path.exists(bak):
        os.remove(bak)
    os.rename(dst, bak)
    shutil.copy2(src, dst)
    print("  旧程序仍在运行，已重命名为 %s（下次启动新版本生效）" % os.path.basename(bak))
    return dst


def main() -> int:
    required = [
        os.path.join(ROOT, "branch_app.py"),
        os.path.join(ROOT, "branch_web", "index.html"),
        os.path.join(ROOT, "templates", "template_full.html"),
        os.path.join(ROOT, "templates", "template.html"),
        os.path.join(ROOT, "freeman_excel.py"),
        os.path.join(ROOT, "input", "market_data_202609.xlsx"),
    ]
    for p in required:
        if not os.path.exists(p):
            print("缺少文件: " + p)
            return 1

    cmd = [
        PY, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--console",
        "--name", "InsuranceMarketAnalyzer",
        "--distpath", os.path.join(ROOT, "dist"),
        "--workpath", os.path.join(ROOT, "build"),
        "--specpath", os.path.join(ROOT, "build"),
        "--add-data", os.path.join(ROOT, "branch_web") + os.pathsep + "branch_web",
        "--add-data", os.path.join(ROOT, "templates") + os.pathsep + "templates",
        "--add-data", os.path.join(ROOT, "schemas") + os.pathsep + "schemas",
        "--add-data", os.path.join(ROOT, "input", "market_data_202609.xlsx")
                      + os.pathsep + "input",
        "--hidden-import", "pandas",
        "--hidden-import", "openpyxl",
        "--hidden-import", "openpyxl.cell._writer",
        "--hidden-import", "numpy",
        "--hidden-import", "flask",
        "--hidden-import", "jinja2",
        "--hidden-import", "werkzeug",
        "--hidden-import", "werkzeug.serving",
        "--hidden-import", "xlrd",
        "--hidden-import", "freeman_excel",
        "--hidden-import", "branch_analysis.c1_loader",
        "--hidden-import", "branch_analysis.topics",
        "--hidden-import", "branch_analysis.topic_html",
        "--hidden-import", "branch_analysis.webapp",
        "--hidden-import", "branch_analysis.schema_registry",
        "--hidden-import", "branch_analysis.universal",
        "--hidden-import", "branch_analysis.ai_bridge",
        "--exclude-module", "psycopg2",
        "--exclude-module", "sqlalchemy",
        "--exclude-module", "matplotlib",
        "--exclude-module", "tkinter",
        "--exclude-module", "PyQt5",
        "--exclude-module", "pytest",
        "--exclude-module", "IPython",
        "--exclude-module", "notebook",
        "branch_app.py",
    ]
    print("开始打包三险 EXE v%s ..." % APP_VERSION)
    r = subprocess.call(cmd, cwd=ROOT)
    if r != 0:
        print("PyInstaller 打包失败，退出码", r)
        return r

    src = os.path.join(ROOT, "dist", "InsuranceMarketAnalyzer.exe")
    if not os.path.exists(src):
        print("未找到产物: " + src)
        return 1
    os.makedirs(os.path.join(ROOT, "release"), exist_ok=True)
    cn = os.path.join(ROOT, "release", CN_NAME + ".exe")
    out = _install(src, cn)
    print("\n完成：%s" % out)
    print("  大小: %.1f MB" % (os.path.getsize(src) / 1024 / 1024))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
