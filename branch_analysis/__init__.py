# -*- coding: utf-8 -*-
"""branch_analysis — 财险地市三险对比分析核心包。

设计目标：
  1. 零数据库依赖：输入为 Excel，输出为多 Sheet Excel 报告 + 分表 CSV/ZIP。
  2. 可整体迁出：本目录可原样复制为独立项目，仅需 input/*.xlsx 即可运行。
  3. 三种入口共用同一编排：Web 前端 / 命令行 / 单文件可执行程序。

模块依赖：
  loader     → pandas（+ adapter 处理宽表）
  c1_loader  → pandas + loader（C1 分险种细表 → 子险种明细层 + 四大类标准层）
  metrics    → pandas + loader
  sheets     → metrics + loader
  report     → openpyxl + sheets
  topics     → pandas + c1_loader（安责险 / 非农非车 / 差异核对三专题）
  topic_html → topics（自包含离线 HTML 报告）
  pipeline   → 以上全部，统一入口（含格式探测 probe_file）
  webapp     → Flask + pipeline（仅 Web/EXE 入口加载）
  schema_registry → 外置识别规则 / AI 连接配置（v2.2，EXE 同级目录可写）
  universal  → 按外置 JSON 规则把任意 Excel 转成标准数据层
  ai_bridge  → 结构诊断 / WorkBuddy 文件握手 / OpenAI 兼容直连（默认不联网）

没有任何模块 import 数据库驱动；除显式点击「AI 自动配置」外不发起任何网络请求。
"""
from .config import APP_NAME, APP_VERSION

__version__ = APP_VERSION
__all__ = ["config", "loader", "adapter", "c1_loader", "metrics", "sheets",
           "report", "topics", "topic_html", "pipeline", "webapp",
           "schema_registry", "universal", "ai_bridge"]
