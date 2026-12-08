# -*- coding: utf-8 -*-
"""AI 桥接层：结构诊断 → 提示词 → WorkBuddy 文件握手 / OpenAI 兼容智能体 → 规则落盘。

三种接入方式（默认完全离线，只有显式配置并点击才会联网）：
  1. handshake：程序把「结构诊断 + 提示词」写到 ai_inbox/*.request.md，
     用 WorkBuddy（或其它能读写本地文件的智能体）读取后回写 *.response.json，
     再点「导入回包」即可；全程零网络。
  2. openai：配置任意 OpenAI 兼容 /chat/completions 端点（云端或本地 Ollama 等），
     点「AI 自动配置」自动完成「诊断 → 生成规则 → 校验 → 保存 → 重新识别」。
  3. manual：把智能体给出的 JSON 直接粘进页面导入。
"""
from __future__ import annotations

import json
import os
import re
import urllib.error
import urllib.request
from datetime import datetime

from .schema_registry import (STANDARD_FIELDS, inbox_dir, load_ai_config,
                              public_ai_config, resolve_api_key, save_schema)

SCHEMA_SPEC = """## 识别规则 JSON 规范（v2.2）

只能输出一个 JSON 对象，顶层字段如下：

| 字段 | 类型 | 说明 |
|---|---|---|
| schema_id | string | 英文/数字/下划线，唯一标识，例如 `hb_monthly_2026` |
| name | string | 中文显示名 |
| kind | string | `long`＝一行一个险种的大类长表（出 8 张分表）；`c1_long`＝含子险种明细（另出 3 份专题）；`wide`＝险种按列平铺的宽表（程序自动逆透视） |
| priority | int | 数字越大越先匹配，建议 10~100 |
| header_row | int 或 int[] | 表头所在行（1 起）。多级表头写 `[2,3,4]`，程序会横向还原分组并拼接 |
| scan_rows | int | 匹配时扫描前几行，默认 6 |
| sheets | object | `{"include":["关键词"],"exclude":["关键词"]}`，按工作表名过滤；空数组＝不过滤 |
| column_map | object | **核心**：标准字段 → 原始列名（字符串或别名数组） |
| category_columns | object | **仅 kind=wide**：险种名 → 该险种的列，如 `{"车险":{"premium_cumulative":"车险/累计保费","premium_current":"车险/当期保费"}}`；只写一个字符串＝只取累计保费 |
| row_filter | object | 仅 kind=wide：`{"exclude_contains":{"区县":["合计","小计"]}}`，剔除县支合计等重复行 |
| add_province | bool | 仅 kind=wide：默认 true，按地市汇总出一行省级数据供份额分母 |
| match | object | 可选：`any_columns` / `all_columns` / `min_columns` / `sheet_name_contains` |
| category_map | object | 原始险种名 → 标准大类（`车险`/`农险`/`非农非车险`/`全险种`） |
| total_markers | string[] | 认定为「合计行」的关键词，如 `["合计","全省","总计"]` |
| topics | string[] | `c1_long` 时可填 `anza`/`nonmotor`/`gap` |
| month_source | string | `auto`（列→文件名→参数） / `filename` / `const` |
| month_const | string | month_source=const 时的报告期，如 `2026-09` |
| note | string | 备注 |

### column_map 允许的标准字段
""" + "、".join("`%s`" % f for f in STANDARD_FIELDS) + """

### column_map 的值支持四种写法
- 精确列名或别名数组：`"company_name": ["公司名称","主体名称","保险公司"]`
- 列序号：`"region": "col:2"` 或 `2`（0 起）
- 正则：`"premium_cumulative": "re:.*累计保费.*"`
- 常量：`"category": "const:非农非车险"`（整列固定值）
- 表头归一化会自动去掉空格、全角括号和「(万元)」等单位后缀

### 必需映射
- `kind=long`：`company_name`、`category`、`premium_cumulative`
- `kind=c1_long`：`company_name`、`product_name`、`premium_cumulative`
- `kind=wide`：`company_name` + `category_columns`（`region` 可选）

### 判断用哪种 kind
- 每一行只有一个险种，险种名在某一列 → `long`
- 每一行有多个险种列（车险/农险/非车险各占若干列，按「当期/累计」成对出现）→ `wide`
- 表里还有子险种明细（企财险、责任险、种植险…）且需要专题报告 → `c1_long`

### 宽表（wide）写法示例（C3 县支机构保费收入表）
```json
{
  "schema_id": "c3_county",
  "name": "C3 县支机构保费收入月报",
  "kind": "wide",
  "priority": 60,
  "header_row": [2, 3, 4],
  "sheets": {"include": ["县支机构"], "exclude": ["说明"]},
  "column_map": {"region": "地市", "company_name": "机构名称"},
  "row_filter": {"exclude_contains": {"区县": ["合计", "小计"]}},
  "category_columns": {
    "全险种":   {"premium_cumulative": "整体 / 累计保费",       "premium_current": "整体 / 当期保费"},
    "车险":     {"premium_cumulative": "车险 / 累计保费",       "premium_current": "车险 / 当期保费"},
    "农险":     {"premium_cumulative": "农险 / 合计 / 累计保费", "premium_current": "农险 / 合计 / 当期保费"},
    "非农非车险": {"premium_cumulative": "非车非农合计 / 累计保费", "premium_current": "非车非农合计 / 当期保费"}
  },
  "month_source": "filename",
  "note": "县支按地市汇总；只有保费，无赔款与同比"
}
```
宽表要点：
- 多级表头的列名用 ` / ` 连接（程序按表头层级拼接），也可写列序号或 `A`/`AB` 这种列字母。
- 同一地市有多行（县支）时程序会自动按「地市+公司+险种」相加，不必自己汇总。
- 若表里自带「XX合计」行，务必用 `row_filter` 排除，否则会重复计数。
- 宽表一般没有同比/赔款，缺的字段留空即可，报告会标注原因。

### 口径约定
- `company_code=ALL` 表示行业合计行，只作份额分母，不参与排名；程序会自动识别
  `total_markers` 命中 `company_name` / `record_type` 的行并标为 ALL。
- 源表没有合计行时，程序会自动按明细汇总补 ALL 行；
  没有父级(大类)行时，`c1_long` 会自动按子险种汇总生成父级行。
- `data_grain` 建议填 `province_by_company` / `city_by_company` / `city_total`；
  缺省时按 `region` 是否有值自动推断。

### 合法示例（普通长表）
```json
{
  "schema_id": "demo_long",
  "name": "示例：某地市月报长表",
  "kind": "long",
  "priority": 50,
  "header_row": 1,
  "column_map": {
    "report_month": ["报告期", "统计月份"],
    "region": ["地市", "地区"],
    "company_name": ["公司名称", "保险公司"],
    "category": ["险种大类", "类别"],
    "premium_cumulative": ["累计保费(万元)", "本年累计保费"],
    "premium_current": ["当月保费"],
    "yoy_pct": ["同比(%)"],
    "claim_amount": ["累计赔款"],
    "loss_ratio_pct": ["简单赔付率(%)"]
  },
  "category_map": {"车险业务": "车险", "农业保险": "农险", "非车险": "非农非车险"},
  "total_markers": ["合计", "全省", "总计"],
  "month_source": "auto",
  "topics": []
}
```
"""

EXAMPLE_BUILTIN_HINT = """内置已支持（无需生成规则）：C1 分险种行业表长表、C1 汇总宽表(320+列)、
原始多级表头月报(14 张表)、标准 12 列长表、四大类宽表。
请只在诊断结果显示「未识别」或用户明确要接入新格式时才生成规则。"""


def _cell(v, redact: bool = True):
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, (int, float)):
        return "<数值>" if redact else v
    if isinstance(v, (datetime,)):
        return "<日期>"
    s = str(v).strip().replace("\n", " ")
    return s[:28]


def _compact(row, redact: bool = True, limit: int = 26):
    """[(列号, 文本)]，丢掉空单元格，控制诊断包体积。"""
    out = []
    for j, v in enumerate(row):
        s = _cell(v, redact)
        if s not in ("", None):
            out.append([j, s])
        if len(out) >= limit:
            break
    return out


def diagnose(path: str, redact: bool = True) -> dict:
    """生成结构诊断包（默认对数值脱敏），供 AI 判断列含义。"""
    from openpyxl import load_workbook
    from .pipeline import probe_file
    out = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "file": os.path.basename(path),
        "size_bytes": os.path.getsize(path) if os.path.exists(path) else 0,
        "redacted": redact,
        "sheets": [],
        "current_probe": {},
        "standard_fields": STANDARD_FIELDS,
        "hint": EXAMPLE_BUILTIN_HINT,
    }
    try:
        out["current_probe"] = probe_file(path)
    except Exception as e:                                    # noqa: BLE001
        out["current_probe"] = {"error": str(e)}
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:                                    # noqa: BLE001
        out["error"] = "无法打开工作簿：%s" % e
        return out
    try:
        for ws in wb.worksheets[:12]:
            try:
                ws.reset_dimensions()
            except Exception:                                 # noqa: BLE001
                pass
            rows = []
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i >= 6:
                    break
                rows.append(_compact(row, redact))
            nonempty_cols = max([len(r) for r in rows] or [0])
            out["sheets"].append({
                "name": ws.title,
                "header_rows_sample": rows[:4],   # 每项为 [列号, 文本]
                "data_rows_sample": rows[4:6],
                "approx_columns": nonempty_cols,
                "sample_row_count": len(rows),
            })
        out["sheet_count"] = len(wb.worksheets)
        out["sheet_sample_note"] = ("表头样例格式为 [列序号, 单元格文本]，"
                                    "已省略空单元格；数值默认替换为 <数值>。")
    finally:
        wb.close()
    return out


def build_prompt(diag: dict) -> str:
    return "\n".join([
        "# 任务：为「财险地市三险分析器」生成一份 Excel 识别规则",
        "",
        "你是数据工程助手。请**只输出一个 JSON 对象**：不要解释文字、不要 Markdown 代码围栏。",
        "规则将被保存到本机的 `schemas/` 目录，程序随后用它自动识别同类 Excel。",
        "",
        SCHEMA_SPEC,
        "",
        "## 待识别文件的结构诊断（数值已脱敏，仅保留表头与样例文本）",
        "",
        "```json",
        json.dumps(diag, ensure_ascii=False, separators=(",", ":")),
        "```",
        "",
        "## 输出要求",
        "1. `header_rows_sample` / `data_rows_sample` 的每一项是 `[列序号, 单元格文本]`，",
        "   空单元格已省略；据此判断表头在第几行、每个标准字段对应第几列。多级表头用 header_row 数组。",
        "2. `column_map` 必须覆盖该 kind 的全部必需字段；列名请照抄诊断里的原文。",
        "3. 同类表以后每月会换数据但列结构不变，规则要靠列名而非具体数值。",
        "4. 若 `current_probe.format` 已经是某个内置格式且能正常识别，输出",
        "   `{\"no_rule_needed\": true, \"reason\": \"...\"}` 即可。",
        "5. 只输出 JSON。",
    ])


def write_handshake(diag: dict, prompt: str) -> dict:
    """写 WorkBuddy 文件握手请求；返回落盘文件路径。"""
    d = inbox_dir()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    md = os.path.join(d, stamp + ".request.md")
    js = os.path.join(d, stamp + ".request.json")
    readme = os.path.join(d, "README.txt")
    with open(md, "w", encoding="utf-8") as f:
        f.write(prompt)
    with open(js, "w", encoding="utf-8") as f:
        json.dump(diag, f, ensure_ascii=False, indent=2)
    if not os.path.exists(readme):
        with open(readme, "w", encoding="utf-8") as f:
            f.write(
                "WorkBuddy / 智能体文件握手目录\n"
                "================================\n"
                "1) 程序会在这里写出 <时间戳>.request.md（提示词）和 .request.json（结构诊断）。\n"
                "2) 让 WorkBuddy 读取 .request.md，把它的回复（纯 JSON 规则）保存为\n"
                "   同目录下的 <任意名字>.response.json 或 <任意名字>.schema.json。\n"
                "3) 回到程序页面，点「导入 WorkBuddy 回包」；也可直接把 JSON 粘进\n"
                "   「粘贴规则 JSON」框导入。\n"
                "4) 导入成功的规则保存在上一级 schemas/ 目录，随程序文件夹一起迁移。\n"
                "5) 成功导入的回包会被重命名为 *.imported，不会重复导入。\n\n"
                "给 WorkBuddy 的一句话指令：\n"
                "  请读取 ai_inbox 里最新的 .request.md，严格按其中的规范生成识别规则，\n"
                "  并把纯 JSON 结果保存为 ai_inbox 里的 <时间戳>.response.json。\n")
    return {"request_md": md, "request_json": js, "readme": readme,
            "reply_glob": os.path.join(d, "*.response.json"),
            "inbox_dir": d}


def extract_json(text: str) -> dict:
    """从 LLM 回复里稳健提取 JSON 对象（支持代码围栏与前后解释文字）。"""
    if not text:
        raise ValueError("智能体返回内容为空。")
    t = str(text).strip()
    t = re.sub(r"^```(?:json|JSON)?\s*", "", t)
    t = re.sub(r"\s*```$", "", t)
    try:
        obj = json.loads(t)
    except json.JSONDecodeError:
        start = t.find("{")
        end = t.rfind("}")
        if start < 0 or end <= start:
            raise ValueError("智能体回复中找不到 JSON 对象。前 200 字：" + t[:200])
        try:
            obj = json.loads(t[start:end + 1])
        except json.JSONDecodeError as e:
            raise ValueError("智能体回复不是合法 JSON：%s" % e)
    if not isinstance(obj, dict):
        raise ValueError("智能体回复必须是 JSON 对象。")
    return obj


def _endpoint(base_url: str) -> str:
    u = str(base_url or "").strip().rstrip("/")
    if not u:
        raise ValueError("尚未配置 API 地址（base_url）。")
    if not u.startswith(("http://", "https://")):
        u = "http://" + u
    if u.endswith("/chat/completions"):
        return u
    return u + "/chat/completions"


def call_llm(prompt: str, cfg: dict | None = None, system: str | None = None) -> str:
    """调用 OpenAI 兼容 /chat/completions，返回助手文本。"""
    cfg = cfg or load_ai_config()
    o = cfg.get("openai") or {}
    url = _endpoint(o.get("base_url"))
    model = str(o.get("model") or "").strip() or "gpt-4o-mini"
    key = resolve_api_key(cfg)
    body = {
        "model": model,
        "messages": ([{"role": "system", "content": system or
                       "你是严谨的数据工程助手，只输出用户要求的 JSON，不输出解释。"}]
                     if system is not False else []) +
                    [{"role": "user", "content": prompt}],
        "temperature": 0,
        "stream": False,
    }
    headers = {"Content-Type": "application/json"}
    if key:
        headers["Authorization"] = "Bearer " + key
    req = urllib.request.Request(url, data=json.dumps(body, ensure_ascii=False).encode("utf-8"),
                                 headers=headers, method="POST")
    timeout = int(o.get("timeout") or 90)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", "replace")[:400]
        raise RuntimeError("智能体接口返回 HTTP %s：%s" % (e.code, detail))
    except Exception as e:                                    # noqa: BLE001
        raise RuntimeError("无法连接智能体接口 %s：%s" % (url, e))
    try:
        j = json.loads(raw)
        return j["choices"][0]["message"]["content"]
    except Exception:                                         # noqa: BLE001
        # 兼容部分网关直接返回文本
        if raw.strip().startswith("{"):
            return raw
        raise RuntimeError("智能体响应格式无法解析（前 300 字）：" + raw[:300])


def test_connection(cfg: dict | None = None) -> dict:
    """自检当前连接方式。

    文件握手 / 离线模式本来就没有 API 地址，不能拿 base_url 去报错；
    这里按模式给出各自的检查结论。
    """
    cfg = cfg or load_ai_config()
    mode = str(cfg.get("mode") or "off")
    t0 = datetime.now()
    if mode == "handshake":
        d = inbox_dir()
        writable, err = True, ""
        try:
            os.makedirs(d, exist_ok=True)
            probe = os.path.join(d, ".write_test")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(probe)
        except Exception as exc:                              # noqa: BLE001
            writable, err = False, str(exc)
        msg = ("文件握手模式不需要 API 地址。握手目录%s：%s\n"
               "用法：② 生成诊断 + 写握手文件 → 把 ai_inbox 里最新的 *.request.md 交给 "
               "WorkBuddy → ③ 导入回包。" % ("可写" if writable else "不可写", d))
        if err:
            msg += "\n写入失败原因：" + err
        return {"ok": writable, "mode": mode, "reply": "",
                "elapsed_ms": int((datetime.now() - t0).total_seconds() * 1000),
                "message": msg, "error": "" if writable else msg}
    if mode != "openai":
        return {"ok": True, "mode": "off", "reply": "",
                "elapsed_ms": 0,
                "message": "当前是「关闭（完全离线）」模式，没有需要测试的连接；"
                           "内置格式与已加载的规则照常可用。要做新格式适配，请先在①选择"
                           "「WorkBuddy 文件握手」或「OpenAI 兼容 HTTP 直连」并保存。"}
    try:
        reply = call_llm("只回复两个字：正常", cfg)
        return {"ok": True, "mode": mode,
                "elapsed_ms": int((datetime.now() - t0).total_seconds() * 1000),
                "reply": str(reply).strip()[:120]}
    except Exception as e:                                    # noqa: BLE001
        msg = str(e)
        if "base_url" in msg:
            msg = "还没填 API 地址（base_url）。若用本机 WorkBuddy 免联网，请把模式改成「文件握手」。"
        return {"ok": False, "mode": mode,
                "elapsed_ms": int((datetime.now() - t0).total_seconds() * 1000),
                "error": msg}


def auto_configure(path: str, cfg: dict | None = None) -> dict:
    """完整链路：诊断 → LLM → 校验 → 保存规则 → 重新探测。

    安全闸门：必须显式把模式保存为 openai，避免误触导致数据外发。
    """
    from .pipeline import probe_file
    cfg = cfg or load_ai_config()
    if str(cfg.get("mode") or "off") != "openai":
        raise ValueError("请先在「连接方式配置」把模式切换为「OpenAI 兼容 HTTP 直连」并保存；"
                         "默认模式完全离线，不会发起任何网络请求。")
    diag = diagnose(path)
    prompt = build_prompt(diag)
    text = call_llm(prompt, cfg)
    obj = extract_json(text)
    if obj.get("no_rule_needed"):
        return {"ok": True, "no_rule_needed": True,
                "reason": obj.get("reason", "智能体判断内置格式已可识别"),
                "probe": probe_file(path)}
    sch = save_schema(obj, source="ai_openai")
    match = None
    try:
        from .schema_registry import match_schema
        match = match_schema(path, sch)
    except Exception:                                         # noqa: BLE001
        pass
    return {"ok": True, "no_rule_needed": False, "schema": {
        "schema_id": sch["schema_id"], "name": sch["name"], "kind": sch["kind"],
        "path": sch["path"], "topics": sch["topics"]},
        "match": match, "probe": probe_file(path), "raw_reply": text[:1500]}


def import_responses() -> dict:
    """扫描 ai_inbox 里的回包并导入；成功文件重命名为 .imported。"""
    d = inbox_dir()
    files = [os.path.join(d, f) for f in sorted(os.listdir(d))
             if f.lower().endswith((".response.json", ".schema.json", ".response.md"))]
    imported, failed = [], []
    for p in files:
        try:
            with open(p, encoding="utf-8") as f:
                obj = extract_json(f.read())
            if obj.get("no_rule_needed"):
                failed.append({"file": os.path.basename(p), "error": "智能体判定无需新增规则"})
                continue
            sch = save_schema(obj, source="ai_handshake")
            os.rename(p, p + ".imported")
            imported.append({"schema_id": sch["schema_id"], "name": sch["name"],
                             "kind": sch["kind"], "file": os.path.basename(p)})
        except Exception as e:                                 # noqa: BLE001
            failed.append({"file": os.path.basename(p), "error": str(e)[:200]})
    return {"ok": bool(imported), "imported": imported, "failed": failed,
            "scanned": len(files), "inbox_dir": d}
