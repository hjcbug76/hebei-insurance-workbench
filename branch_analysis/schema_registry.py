# -*- coding: utf-8 -*-
"""外置表格识别规则 + AI 连接配置的存储层（v2.2 新增）。

设计目标：程序不再只认 C1。任何新 Excel 都可以通过一份 JSON 规则接入，
规则可以由 WorkBuddy / 其它智能体生成，也可以手写，无需改代码、无需重新打包。

目录（默认在 EXE 同级，随文件夹整体拷贝到任意盘符都有效）：
    schemas/        识别规则 *.json（内置规则不落盘，只作为说明展示）
    ai_inbox/       WorkBuddy 文件握手：*.request.md / *.response.json
    ai_config.json  AI 连接配置

若 EXE 所在目录不可写（例如放进 C:\\Program Files），自动回落到
%APPDATA%\\InsuranceMarketAnalyzer\\，并在前端显示实际目录。
"""
from __future__ import annotations

import json
import os
import re
import sys
import tempfile
from datetime import datetime

APP_DIR_NAME = "InsuranceMarketAnalyzer"

# 内置识别能力（只读描述，供前端/AI 参考；实际执行仍是各自的专用解析器）
BUILTIN_SCHEMAS = [
    {"schema_id": "builtin_c1_long", "name": "C1 分险种行业表（长表）",
     "kind": "c1_long", "builtin": True,
     "match": "含 product_name / product_level / premium_cumulative / company_name",
     "topics": ["anza", "nonmotor", "gap"],
     "note": "转换结果工作簿（C_车险/C_农险/C_非农非车行业表）走此规则"},
    {"schema_id": "builtin_c1_wide", "name": "C1 汇总宽表（320+ 列）",
     "kind": "c1_wide", "builtin": True,
     "match": "含 total_premium_cumulative 且 ≥100 列、≥15 个 nonmotor_/motor_/agri_ 列",
     "topics": ["anza", "nonmotor", "gap"], "note": "按列名前缀逆透视成子险种明细"},
    {"schema_id": "builtin_c1_raw", "name": "原始多级表头月报（14 张表）",
     "kind": "c1_raw", "builtin": True,
     "match": "≥5 张工作表且半数列名为 Unnamed", "topics": ["anza", "nonmotor", "gap"],
     "note": "已支持 dimension 元数据损坏、4 级嵌套表头、保证保险异名指标"},
    {"schema_id": "builtin_standard_long", "name": "标准长表（12 列）",
     "kind": "long", "builtin": True,
     "match": "含 report_month/data_grain/region/company_code/category/premium_cumulative",
     "topics": [], "note": "中文列名自动映射；出 8 张大类分表"},
    {"schema_id": "builtin_wide4", "name": "四大类宽表（26 列）",
     "kind": "wide4", "builtin": True,
     "match": "含 motor_/agri_/nonmotor_/total_ 四大类累计保费列",
     "topics": [], "note": "自动逆透视为标准长表"},
]

# 标准字段：AI 生成的规则只能映射到这些字段
STANDARD_FIELDS = [
    "report_month", "data_grain", "region", "region_code", "county",
    "company_code", "company_name", "record_type",
    "category", "product_name", "product_parent", "product_level", "product_category",
    "premium_cumulative", "premium_current", "yoy_pct", "market_share_pct",
    "claim_amount", "loss_ratio_pct",
]
REQUIRED_BY_KIND = {
    "long": ["company_name", "category", "premium_cumulative"],
    "c1_long": ["company_name", "product_name", "premium_cumulative"],
    "wide": ["company_name"],          # region 可选（省级表没有地市列）
}
VALID_KINDS = ("long", "c1_long", "wide")


def _candidate_roots() -> list[str]:
    if getattr(sys, "frozen", False):
        primary = os.path.dirname(os.path.abspath(sys.executable))
    else:
        # __file__ = <root>/branch_analysis/schema_registry.py → 上两级 = <root>
        primary = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    appdata = os.environ.get("APPDATA") or tempfile.gettempdir()
    return [primary, os.path.join(appdata, APP_DIR_NAME),
            os.path.join(tempfile.gettempdir(), APP_DIR_NAME)]


EXAMPLE_SCHEMA_TXT = """这是一份「识别规则」示例，供 WorkBuddy / 智能体 / 人工参考。
文件名以 .txt 结尾，程序不会加载它；改名为 xxx.json 后才会生效（也可在网页里粘贴导入）。

适用：普通长表（只有四大类，出 8 张分表）。若表里有子险种明细，请改用 kind=c1_long
并补 product_name / product_level / product_category 映射。

{
  "schema_id": "demo_long_2026",
  "name": "示例：某地市月报长表",
  "kind": "long",
  "priority": 10,
  "header_row": 1,
  "sheets": {"include": [], "exclude": ["说明", "封面"]},
  "column_map": {
    "report_month": ["报告期", "统计月份"],
    "region": ["地市", "地区"],
    "company_name": ["公司名称", "保险公司", "主体名称"],
    "category": ["险种大类", "类别"],
    "premium_cumulative": ["累计保费(万元)", "本年累计保费"],
    "premium_current": ["当月保费", "本期保费"],
    "yoy_pct": ["同比(%)", "累计同比"],
    "claim_amount": ["累计赔款", "已决赔款"],
    "loss_ratio_pct": ["简单赔付率(%)", "赔付率"]
  },
  "category_map": {"车险业务": "车险", "农业保险": "农险", "非车险": "非农非车险"},
  "total_markers": ["合计", "全省", "总计"],
  "match": {"min_columns": 5},
  "month_source": "auto",
  "topics": [],
  "note": "列名按原文填写；同类表以后每月换数据但列结构不变，规则靠列名而非数值。"
}

字段规范、正则/列号/常量写法、以及 c1_long 示例，见程序页面「AI 智能适配」生成的提示词，
或《AI智能体接入指南.md》。
"""

INBOX_README = """WorkBuddy / 智能体文件握手目录
================================
1) 程序会在这里写出 <时间戳>.request.md（提示词）和 .request.json（结构诊断，数值已脱敏）。
2) 让 WorkBuddy 读取 .request.md，把回复的纯 JSON 规则保存为
   同目录下的 <任意名字>.response.json 或 <任意名字>.schema.json。
3) 回到程序页面「AI 智能适配」点「导入 WorkBuddy 回包」；
   也可直接把 JSON 粘进「粘贴规则 JSON」框点导入。
4) 导入成功的规则保存在上一级 schemas/ 目录，随程序文件夹一起迁移。
5) 成功导入的回包会重命名为 *.imported，不会重复导入。

给 WorkBuddy 的一句话指令：
  请读取 ai_inbox 里最新的 .request.md，严格按其中规范生成识别规则，
  并把纯 JSON 结果保存为 ai_inbox 里的 <时间戳>.response.json。
"""


C3_SEED_SCHEMA = {
    "schema_id": "c3_county_premium",
    "name": "C3 县支机构保费收入月报（宽表）",
    "kind": "wide",
    "priority": 60,
    "header_row": [2, 3, 4],
    "sheets": {"include": ["县支机构"], "exclude": ["说明", "封面"]},
    "column_map": {"region": "地市", "county": "区县", "company_name": "机构名称"},
    "row_filter": {"exclude_contains": {"区县": ["合计", "小计"]}},
    "category_columns": {
        "全险种": {"premium_cumulative": "整体 / 累计保费",
                 "premium_current": "整体 / 当期保费"},
        "车险": {"premium_cumulative": "车险 / 累计保费",
               "premium_current": "车险 / 当期保费"},
        "农险": {"premium_cumulative": "农险 / 合计 / 累计保费",
               "premium_current": "农险 / 合计 / 当期保费"},
        "非农非车险": {"premium_cumulative": "非车非农合计 / 累计保费",
                  "premium_current": "非车非农合计 / 当期保费"},
    },
    "match": {"all_columns": ["机构名称", "区县"], "min_columns": 10},
    "total_markers": ["合计", "全省", "总计", "小计"],
    "month_source": "filename",
    "add_province": True,
    "topics": ["county"],
    "source": "seed",
    "note": "行协 C3 表：县支按地市汇总，同时保留区县列用于县支专题分析；"
            "只有保费，没有赔款与同比。换月份只改文件名，规则不用动。",
}


def _upgrade_c3_schema(path: str):
    """老版本生成的 C3 规则补齐「区县」映射与县支专题（保留用户其它改动）。"""
    try:
        with open(path, encoding="utf-8") as f:
            s = json.load(f)
        changed = False
        cmap = s.get("column_map")
        if isinstance(cmap, dict) and "county" not in cmap:
            cmap["county"] = "区县"
            changed = True
        topics = s.get("topics")
        if not isinstance(topics, list):
            topics = []
        if "county" not in topics:
            topics.append("county")
            s["topics"] = topics
            changed = True
        if changed:
            s["upgraded_at"] = __import__("datetime").datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with open(path, "w", encoding="utf-8") as f:
                json.dump(s, f, ensure_ascii=False, indent=2)
    except Exception:                                         # noqa: BLE001
        pass


def _seed_examples(root: str):
    """首次启动生成示例与说明；C3 规则直接生效（行协县支表开箱可用）。"""
    try:
        s = os.path.join(root, "schemas", "示例识别规则_改后缀为json才生效.txt")
        if not os.path.exists(s):
            with open(s, "w", encoding="utf-8") as f:
                f.write(EXAMPLE_SCHEMA_TXT)
        c3 = os.path.join(root, "schemas", "c3_county_premium.json")
        if not os.path.exists(c3):
            with open(c3, "w", encoding="utf-8") as f:
                json.dump(C3_SEED_SCHEMA, f, ensure_ascii=False, indent=2)
        else:
            _upgrade_c3_schema(c3)
        r = os.path.join(root, "ai_inbox", "README.txt")
        if not os.path.exists(r):
            with open(r, "w", encoding="utf-8") as f:
                f.write(INBOX_README)
    except Exception:                                         # noqa: BLE001
        pass


def config_root() -> str:
    """返回可写的外部配置根目录；首次调用会创建 schemas/ 与 ai_inbox/。"""
    for root in _candidate_roots():
        try:
            os.makedirs(root, exist_ok=True)
            probe = os.path.join(root, ".write_test")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(probe)
            for sub in ("schemas", "ai_inbox"):
                os.makedirs(os.path.join(root, sub), exist_ok=True)
            _seed_examples(root)
            return root
        except Exception:                                     # noqa: BLE001
            continue
    return os.path.join(tempfile.gettempdir(), APP_DIR_NAME)


def schemas_dir() -> str:
    d = os.path.join(config_root(), "schemas")
    os.makedirs(d, exist_ok=True)
    return d


def inbox_dir() -> str:
    d = os.path.join(config_root(), "ai_inbox")
    os.makedirs(d, exist_ok=True)
    return d


def config_path() -> str:
    return os.path.join(config_root(), "ai_config.json")


DEFAULT_AI_CONFIG = {
    "mode": "off",                 # off | handshake | openai
    "auto_apply": True,
    "openai": {"base_url": "", "api_key": "", "model": "", "timeout": 90},
    "handshake": {"watch": True},
    "privacy": "默认不联网；仅当模式=openai 且点击「AI 自动配置」时才发起请求。",
}


def load_ai_config() -> dict:
    cfg = json.loads(json.dumps(DEFAULT_AI_CONFIG))
    try:
        with open(config_path(), encoding="utf-8") as f:
            saved = json.load(f)
        if isinstance(saved, dict):
            cfg.update({k: v for k, v in saved.items() if k != "openai"})
            if isinstance(saved.get("openai"), dict):
                cfg["openai"].update(saved["openai"])
    except Exception:                                         # noqa: BLE001
        pass
    return cfg


def save_ai_config(cfg: dict) -> dict:
    cur = load_ai_config()
    cur["mode"] = str(cfg.get("mode") or "off")
    cur["auto_apply"] = bool(cfg.get("auto_apply", True))
    incoming = cfg.get("openai") or {}
    # api_key 传 "******" 表示保持原值不变（前端不回显明文）
    for k in ("base_url", "model", "timeout"):
        if k in incoming:
            cur["openai"][k] = incoming[k]
    if "api_key" in incoming and incoming["api_key"] != "******":
        cur["openai"]["api_key"] = str(incoming["api_key"] or "")
    cur["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(config_path(), "w", encoding="utf-8") as f:
        json.dump(cur, f, ensure_ascii=False, indent=2)
    return cur


def public_ai_config() -> dict:
    cfg = load_ai_config()
    out = json.loads(json.dumps(cfg))
    key = out.get("openai", {}).get("api_key", "")
    out["openai"]["api_key"] = "******" if key else ""
    out["has_api_key"] = bool(key)
    out["config_root"] = config_root()
    out["schemas_dir"] = schemas_dir()
    out["inbox_dir"] = inbox_dir()
    return out


def resolve_api_key(cfg: dict) -> str:
    """支持 env:VAR 形式，避免密钥落盘。"""
    key = str(cfg.get("openai", {}).get("api_key") or "")
    if key.startswith("env:"):
        return os.environ.get(key[4:].strip(), "")
    return key


# ---------------------------------------------------------------- 规则校验
def validate_schema(obj: dict) -> dict:
    """校验并规范化 AI/用户给出的规则；不合法时抛 ValueError。"""
    if not isinstance(obj, dict):
        raise ValueError("规则必须是 JSON 对象。")
    out = json.loads(json.dumps(obj))
    sid = str(out.get("schema_id") or "").strip()
    if not sid:
        sid = "sheet_" + datetime.now().strftime("%m%d%H%M%S")
    sid = re.sub(r"[^0-9A-Za-z_\-\u4e00-\u9fa5]", "_", sid)[:60]
    out["schema_id"] = sid
    out["name"] = str(out.get("name") or sid).strip()[:80]
    kind = str(out.get("kind") or "long").strip()
    if kind not in VALID_KINDS:
        raise ValueError("kind 只能是 long（大类长表）/ c1_long（含子险种明细）/ "
                         "wide（宽表，按险种拆列）；当前值：%s" % kind)
    out["kind"] = kind
    cmap = out.get("column_map")
    if not isinstance(cmap, dict) or not cmap:
        raise ValueError("缺少 column_map（标准字段 → 原始列名/别名/列号 的映射）。")
    norm_map = {}
    for k, v in cmap.items():
        if k not in STANDARD_FIELDS and k != "report_month":
            raise ValueError("column_map 中出现未知标准字段：%s" % k)
        if isinstance(v, (list, tuple)):
            norm_map[k] = [str(x) for x in v]
        else:
            norm_map[k] = str(v)
    out["column_map"] = norm_map
    if kind == "wide":
        cc = out.get("category_columns")
        if not isinstance(cc, dict) or not cc:
            raise ValueError("宽表规则必须提供 category_columns，例如 "
                             '{"车险": {"premium_cumulative": "车险 / 累计保费", '
                             '"premium_current": "车险 / 当期保费"}}')
        norm_cc = {}
        for name, spec in cc.items():
            if isinstance(spec, str):
                spec = {"premium_cumulative": spec}
            if not isinstance(spec, dict) or not spec:
                raise ValueError("category_columns[%s] 必须是列名或 {premium_cumulative: ...} 对象" % name)
            norm_cc[str(name).strip()] = {str(k): v for k, v in spec.items()}
        out["category_columns"] = norm_cc
    missing = [c for c in REQUIRED_BY_KIND[kind] if c not in norm_map]
    if missing:
        raise ValueError("缺少必需字段映射：%s" % "、".join(missing))
    out.setdefault("header_row", 1)
    out.setdefault("scan_rows", 6)
    out.setdefault("sheets", {"include": [], "exclude": []})
    out.setdefault("match", {})
    out.setdefault("category_map", {})
    out.setdefault("value_map", {})
    out.setdefault("total_markers", ["合计", "全省", "总计", "小计"])
    out.setdefault("topics", ["anza", "nonmotor", "gap"] if kind == "c1_long" else [])
    out.setdefault("month_source", "auto")
    out.setdefault("month_const", "")
    out.setdefault("note", "")
    out["builtin"] = False
    out["created_at"] = out.get("created_at") or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    out["source"] = out.get("source") or "manual"
    try:
        out["header_row"] = ([int(x) for x in out["header_row"]]
                             if isinstance(out["header_row"], (list, tuple))
                             else int(out["header_row"]))
    except Exception:                                         # noqa: BLE001
        out["header_row"] = 1
    if isinstance(out["topics"], str):
        out["topics"] = [x.strip() for x in out["topics"].split(",") if x.strip()]
    out["topics"] = [t for t in out["topics"] if t in ("anza", "nonmotor", "gap")]
    return out


def save_schema(obj: dict, source: str = "manual") -> dict:
    obj = json.loads(json.dumps(obj))
    obj["source"] = source
    sch = validate_schema(obj)
    p = os.path.join(schemas_dir(), sch["schema_id"] + ".json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(sch, f, ensure_ascii=False, indent=2)
    sch["path"] = p
    return sch


def delete_schema(schema_id: str) -> bool:
    sid = re.sub(r"[^0-9A-Za-z_\-\u4e00-\u9fa5]", "_", str(schema_id))
    p = os.path.join(schemas_dir(), sid + ".json")
    if os.path.isfile(p):
        os.remove(p)
        return True
    return False


def list_schemas() -> list:
    """内置 + 外部规则清单。外部规则按 priority 降序、创建时间升序。"""
    out = [dict(x) for x in BUILTIN_SCHEMAS]
    d = schemas_dir()
    for fn in sorted(os.listdir(d)):
        if not fn.lower().endswith(".json"):
            continue
        try:
            with open(os.path.join(d, fn), encoding="utf-8") as f:
                s = json.load(f)
            s["builtin"] = False
            s["path"] = os.path.join(d, fn)
            out.append(s)
        except Exception:                                     # noqa: BLE001
            out.append({"schema_id": os.path.splitext(fn)[0], "name": fn,
                        "builtin": False, "invalid": True, "path": os.path.join(d, fn)})
    out.sort(key=lambda s: (-(int(s.get("priority", 0) or 0)),
                            str(s.get("created_at", ""))))
    return out


def external_schemas() -> list:
    return [s for s in list_schemas() if not s.get("builtin") and not s.get("invalid")]


def norm_text(v) -> str:
    """列名归一化：去空白/全角括号/单位后缀，便于模糊匹配。"""
    t = str(v).strip().replace("\u3000", " ")
    t = re.sub(r"\s+", "", t)
    t = t.replace("（", "(").replace("）", ")").replace("％", "%")
    t = re.sub(r"\((?:万元|万|元|%|件|笔|人|个)\)", "", t, flags=re.I)
    return t.lower()


def _alias_tokens(field: str, spec) -> list[str]:
    tokens = [spec] if isinstance(spec, str) else list(spec)
    out = []
    for t in tokens:
        t = str(t).strip()
        if not t:
            continue
        if t.lower().startswith("re:"):
            out.append(("re", t[3:]))
        elif t.lower().startswith("col:"):
            out.append(("col", t[4:]))
        elif t.lower().startswith("const:"):
            out.append(("const", t[6:]))
        elif t.isdigit():
            out.append(("col", t))
        else:
            out.append(("text", norm_text(t)))
    return out


def match_schema(path: str, schema: dict) -> dict:
    """判断某份 Excel 是否命中外部规则；返回 {matched, score, reason, sheet}。

    只扫描每张表前 scan_rows 行的所有单元格文本（含多级表头），
    因此不依赖 pandas 的默认表头，也不依赖文件名。
    """
    from .universal import _sheet_grids          # 延迟导入，避免与规则层循环依赖
    try:
        grids = _sheet_grids(path)               # 同时兼容 .xlsx 与老 .xls
    except Exception as e:                                    # noqa: BLE001
        return {"matched": False, "score": 0.0, "reason": "无法打开工作簿：%s" % e}
    scan = max(1, min(12, int(schema.get("scan_rows", 6) or 6)))
    inc = [str(x) for x in (schema.get("sheets", {}).get("include") or [])]
    exc = [str(x) for x in (schema.get("sheets", {}).get("exclude") or [])]
    all_text, sheet_names, col_counts = set(), [], []
    best_sheet = ""
    for name, grid in grids:
        if any(x and x in name for x in exc):
            continue
        if inc and not any(x and x in name for x in inc):
            continue
        sheet_names.append(name)
        ncol = 0
        for row in grid[:scan]:
            ncol = max(ncol, len(row))
            for v in row:
                if v is None:
                    continue
                t = norm_text(v)
                if t:
                    all_text.add(t)
                    if not best_sheet:
                        best_sheet = name
        col_counts.append(ncol)
    if not sheet_names:
        return {"matched": False, "score": 0.0, "reason": "没有符合 sheets 过滤条件的工作表"}

    m = schema.get("match") or {}
    any_cols = [norm_text(x) for x in (m.get("any_columns") or [])]
    all_cols = [norm_text(x) for x in (m.get("all_columns") or [])]
    if not any_cols and not all_cols:
        # 未写 match：由 column_map 的中文别名自动推导
        for field, spec in schema.get("column_map", {}).items():
            for typ, tok in _alias_tokens(field, spec):
                if typ in ("text", "re"):
                    (all_cols if field in REQUIRED_BY_KIND.get(schema.get("kind", "long"), [])
                     else any_cols).append(tok)
    min_cols = int(m.get("min_columns", 0) or 0)
    max_cols = max(col_counts) if col_counts else 0
    if min_cols and max_cols < min_cols:
        return {"matched": False, "score": 0.0,
                "reason": "列数 %d < 规则要求 %d" % (max_cols, min_cols)}
    sheet_hint = [norm_text(x) for x in (m.get("sheet_name_contains") or [])]
    if sheet_hint and not any(h in norm_text(s) for s in sheet_names for h in sheet_hint):
        return {"matched": False, "score": 0.0, "reason": "工作表名不含规则要求的关键词"}

    def hit(tok: str) -> bool:
        if any(c and c in tok for c in ("*", "?", "\\", ".*")):
            try:
                return any(re.search(tok, t) for t in all_text)
            except re.error:
                return False
        return any(tok in t or t in tok for t in all_text)

    got_any = [c for c in any_cols if hit(c)]
    got_all = [c for c in all_cols if hit(c)]
    need = max(1, len(all_cols) + min(len(any_cols), 3))
    score = (len(got_all) + min(len(got_any), 3)) / need
    ok = (not all_cols or len(got_all) == len(all_cols)) and (not any_cols or bool(got_any))
    reason = ("命中 %d/%d 个必需列、%d 个可选列" %
              (len(got_all), len(all_cols), len(got_any))) if ok else \
             ("缺少列：%s" % "、".join([c for c in all_cols if c not in got_all] or ["关键字"]))
    return {"matched": bool(ok), "score": round(score, 3),
            "reason": reason, "sheet": sheet_names[0], "sheets": sheet_names[:12]}


def find_schema_for(path: str, min_priority: int = 0) -> tuple[dict | None, dict]:
    """按 priority 顺序找出第一个命中的外部规则。

    min_priority=50 表示「只要能压过内置识别的高优先级规则」，
    用于内置格式已识别成功时避免被一条宽泛规则误劫持。
    """
    for s in external_schemas():
        if int(s.get("priority", 0) or 0) < min_priority:
            continue
        r = match_schema(path, s)
        if r.get("matched"):
            return s, r
    return None, {"matched": False, "reason": "无外部规则命中"}
