# -*- coding: utf-8 -*-
"""分析编排层：导入 Excel → 识别格式 → 拆分为分表 → 生成报告 → 导出下载物。

Web 前端、命令行、可执行程序共用这一入口，保证三处结果完全一致。
标准长表走原有 8 分表报告；C1 细表额外提供「细粒度专题报告」。
"""
from __future__ import annotations

import os
import re
import shutil
import tempfile
import uuid
import zipfile
from dataclasses import dataclass, field
from datetime import datetime

import pandas as pd

from . import config
from . import metrics as M
from .c1_loader import C1Data, detect_c1, load_c1
from .loader import MarketData, load_market_data, month_tag
from .report import build_report, write_workbook
from .sheets import compute_sheets, sheet_titles
from .topics import TOPIC_LABELS, TopicResult, build_topics


def safe_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|\r\n]', "_", str(name)).strip()[:80] or "sheet"


def _builtin_probe(path: str) -> dict:
    """原有内置识别（C1 / 标准长表 / 四大类宽表）。"""
    c1info = detect_c1(path)
    if c1info:
        kind = ("c1_long" if c1info["long"] else
                "c1_wide" if c1info["wide"] else "c1_raw")
        label = {"c1_long": "C1 分险种行业表", "c1_wide": "C1 汇总宽表",
                 "c1_raw": "原始多级表头月报"}[kind]
        sheets = c1info["long"] or c1info["wide"] or c1info["raw"]
        return {
            "is_c1": True, "format": label, "kind": kind,
            "sheets": sheets[:12],
            "topics": ["anza", "nonmotor", "gap"],
            "topic_labels": TOPIC_LABELS,
            "message": f"识别为{label}（{len(sheets)} 张数据表），可生成细粒度专题报告。",
        }
    from .loader import detect_sheet, DataFormatError
    try:
        s, mode = detect_sheet(path)
        return {
            "is_c1": False, "format": "标准长表" if mode == "long" else "四大类宽表",
            "kind": mode, "sheets": [s], "topics": [], "topic_labels": TOPIC_LABELS,
            "message": f"识别为{'标准长表' if mode == 'long' else '四大类宽表'}"
                       f"（工作表：{s}），可生成 8 张大类分表；"
                       "如需安责险等子险种专题，请导入含子险种明细的 C1 细表。",
        }
    except DataFormatError as exc:
        return {"is_c1": False, "format": "未识别", "kind": "unknown",
                "sheets": [], "topics": [], "topic_labels": TOPIC_LABELS,
                "message": str(exc)}


def builtin_ok(path: str) -> bool:
    """内置识别是否成功（决定外部规则的启用门槛）。"""
    return _builtin_probe(path).get("kind") != "unknown"


def probe_file(path: str) -> dict:
    """导入前探测：内置识别 + 外置规则（AI/手写），完全依据列结构，不读文件名。"""
    from .schema_registry import find_schema_for
    base = _builtin_probe(path)
    ok = base.get("kind") != "unknown"
    sch, m = find_schema_for(path, min_priority=50 if ok else 0)
    if sch:
        topics = list(sch.get("topics") or [])
        return {
            "is_c1": sch.get("kind") == "c1_long",
            "format": "外置规则：" + str(sch.get("name") or sch.get("schema_id")),
            "kind": "schema_" + str(sch.get("kind")),
            "sheets": m.get("sheets", [])[:12],
            "topics": topics, "topic_labels": TOPIC_LABELS,
            "schema_id": sch.get("schema_id"),
            "schema_priority": int(sch.get("priority", 0) or 0),
            "schema_match": m,
            "message": "命中外置识别规则「%s」（%s），%s。" %
                       (sch.get("name"), sch.get("schema_id"), m.get("reason", "")),
        }
    if not ok:
        base["ai_hint"] = ("当前格式未被内置规则识别。可在页面「AI 智能适配」生成结构诊断，"
                           "交由 WorkBuddy 或任意智能体生成识别规则，导入后即可自动分析。")
    return base


@dataclass
class AnalysisResult:
    job_id: str
    report_path: str
    zip_path: str
    csv_paths: dict = field(default_factory=dict)
    sheets: dict = field(default_factory=dict)
    brief: dict = field(default_factory=dict)
    stats: dict = field(default_factory=dict)
    highlights: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    source_name: str = ""
    report_month: str = ""
    report_name: str = ""
    created_at: str = ""
    topics: list = field(default_factory=list)
    capabilities: dict = field(default_factory=dict)
    c1: C1Data | None = None

    def to_dict(self, preview_rows: int = 12) -> dict:
        previews = {}
        for name, df in self.sheets.items():
            head = df.head(preview_rows)
            rows = [[_jsonable(v) for v in r]
                    for r in head.itertuples(index=False, name=None)]
            previews[name] = {
                "columns": [str(c) for c in df.columns],
                "rows": rows, "total": int(len(df)),
            }
        topic_list = []
        for t in self.topics:
            td = t.to_dict()
            td["downloads"] = {k: v.replace("{jid}", self.job_id)
                               for k, v in td["downloads"].items()}
            topic_list.append(td)
        return {
            "job_id": self.job_id,
            "source_name": self.source_name,
            "report_month": self.report_month,
            "report_name": self.report_name,
            "created_at": self.created_at,
            "brief": self.brief,
            "stats": self.stats,
            "highlights": self.highlights,
            "warnings": self.warnings,
            "sheets": sheet_titles(self.sheets),
            "previews": previews,
            "capabilities": self.capabilities,
            "topics": topic_list,
            "downloads": {
                "report": f"/api/download/{self.job_id}/report",
                "zip": f"/api/download/{self.job_id}/sheets.zip",
                "csv": {name: f"/api/download/{self.job_id}/sheet/{i}.csv"
                        for i, name in enumerate(self.sheets)},
            },
        }


def _jsonable(v):
    if v is None or (not isinstance(v, (list, tuple, dict)) and pd.isna(v)):
        return None
    if isinstance(v, float):
        return round(v, 4)
    if hasattr(v, "item"):
        try:
            return v.item()
        except Exception:                                # noqa: BLE001
            pass
    if isinstance(v, (datetime, pd.Timestamp)):
        return str(v)
    return v if isinstance(v, (int, float, str, bool)) else str(v)


def load_any(path: str, month: str | None = None) -> tuple[MarketData, C1Data | None]:
    """外置规则（高优先级）→ C1 细表 → 标准长表 / 四大类宽表。"""
    from .schema_registry import find_schema_for
    sch, _ = find_schema_for(path, min_priority=50 if builtin_ok(path) else 0)
    if sch:
        from .universal import build_from_schema
        md, c1, _info = build_from_schema(path, sch, month=month)
        return md, c1
    info = detect_c1(path)
    if info:
        c1 = load_c1(path, month=month)
        return c1.market_data(), c1
    return load_market_data(path, month=month), None


def analyze(input_path: str,
            out_dir: str | None = None,
            me_code: str | None = None,
            me_name: str | None = None,
            peers: list | None = None,
            top_n: int | None = None,
            month: str | None = None,
            detail_categories: list | None = None,
            include_raw: bool = False,
            topics: list | None = None,
            job_id: str | None = None) -> AnalysisResult:
    """执行完整分析。out_dir 为空时使用系统临时目录。"""
    me_code = (me_code or config.ME_CODE).strip()
    me_name = (me_name or config.ME_NAME).strip()
    peers = [str(p).strip() for p in (peers if peers is not None else config.PEER_CODES)
             if str(p).strip()]
    top_n = max(1, int(top_n if top_n is not None else config.TOP_N))
    job_id = job_id or uuid.uuid4().hex[:12]

    base = out_dir or os.path.join(tempfile.gettempdir(), "insurance_analyzer")
    work = os.path.join(base, job_id)
    os.makedirs(work, exist_ok=True)

    md, c1 = load_any(input_path, month=month)
    capabilities = probe_file(input_path)
    capabilities["topics_generated"] = []

    # ---- 县支规则探测（在拆分表之前确定口径）----
    county_schema = None
    sid = str(capabilities.get("schema_id") or "")
    if sid and "county" in (topics or []):
        from .schema_registry import list_schemas
        county_schema = next((s for s in list_schemas()
                              if str(s.get("schema_id")) == sid), None)
        if county_schema and "county" not in (county_schema.get("column_map") or {}):
            county_schema = None

    sheets = compute_sheets(md, me_code, me_name, peers, top_n,
                            detail_categories=detail_categories,
                            include_raw=include_raw,
                            county_mode=county_schema is not None)

    tag = month_tag(md.report_month)
    report_name = f"{tag}_地市三险对比分析.xlsx"
    report_path = os.path.join(work, report_name)
    build_report(md, report_path, me_code=me_code, peers=peers, top_n=top_n,
                 me_name=me_name, sheets=sheets)

    # 逐张分表导出 CSV（UTF-8 BOM，Excel 直接打开不乱码）
    csv_dir = os.path.join(work, "分表")
    os.makedirs(csv_dir, exist_ok=True)
    csv_paths = {}
    for i, (name, df) in enumerate(sheets.items()):
        p = os.path.join(csv_dir, f"{i:02d}_{safe_filename(name)}.csv")
        df.to_csv(p, index=False, encoding="utf-8-sig")
        csv_paths[name] = p

    # ---- 细粒度专题报告（仅 C1 细表可生成）----
    topic_results = build_topics(c1, topics or [], me_code, me_name, peers, top_n)

    # ---- 县支专题（C3 等含区县列的宽表；与 C1 的地市口径完全独立）----
    county_topic = None
    if county_schema is not None:
        try:
            from .county import build_county
            county_topic = build_county(input_path, county_schema, md.report_month,
                                        me_code, me_name, peers, top_n)
            topic_results.append(county_topic)
        except Exception as exc:                          # noqa: BLE001
            from .topics import TopicResult
            topic_results.append(TopicResult(
                key="county", name="县支市场竞争分析",
                sheets=__import__("collections").OrderedDict([(
                    "0_说明", pd.DataFrame([{"项目": "生成失败",
                                            "内容": f"{type(exc).__name__}: {exc}"}]))]),
                summary={"状态": "生成失败"},
                highlights=[f"县支专题生成失败：{exc}"]))

    for tr in topic_results:
        xp = os.path.join(work, f"{tag}_{safe_filename(tr.name)}.xlsx")
        write_workbook(tr.sheets, xp, title=md.report_month)
        tr.files["xlsx"] = xp
        if tr.html:
            hp = os.path.join(work, f"{tag}_{safe_filename(tr.name)}.html")
            with open(hp, "w", encoding="utf-8") as f:
                f.write(tr.html)
            tr.files["html"] = hp
    capabilities["topics_generated"] = [t.key for t in topic_results]

    zip_path = os.path.join(work, f"{tag}_地市三险对比分析_全部报告.zip")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(report_path, arcname=report_name)
        for name, p in csv_paths.items():
            zf.write(p, arcname=os.path.join("分表CSV", os.path.basename(p)))
        for tr in topic_results:
            for kind, p in tr.files.items():
                zf.write(p, arcname=os.path.join("专题报告", os.path.basename(p)))

    stats = M.overview_stats(md, me_code)
    stats["分表数"] = len(sheets)
    brief = md.brief()
    if c1:
        brief.update(c1.brief())
    if county_topic is not None and "状态" not in county_topic.summary:
        brief.update(county_topic.summary)
        brief["分析口径"] = "县支（地市+区县）"
    brief["专题报告数"] = len(topic_results)
    highlights = (list(county_topic.highlights)
                  if county_topic is not None and "状态" not in county_topic.summary
                  else M.highlights(md, me_code))
    return AnalysisResult(
        job_id=job_id, report_path=report_path, zip_path=zip_path,
        csv_paths=csv_paths, sheets=sheets,
        brief=brief, stats=stats,
        highlights=highlights, warnings=list(md.warnings),
        source_name=os.path.basename(input_path), report_month=md.report_month,
        report_name=report_name,
        created_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        topics=topic_results, capabilities=capabilities, c1=c1,
    )


def cleanup(result: AnalysisResult):
    """删除某次任务的临时产物目录。"""
    d = os.path.dirname(result.report_path)
    if d and os.path.isdir(d):
        shutil.rmtree(d, ignore_errors=True)
