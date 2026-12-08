# -*- coding: utf-8 -*-
"""本地单机 Web 服务（Flask，仅监听 127.0.0.1）。

提供：探测导入格式 → 导入 Excel/CSV → 勾选专题 → 运行分析 → 预览分表
      → 下载主报告 / 分表 CSV / ZIP / 专题报告（Excel + HTML）/ 输入模板。
不联网、不连数据库、不写注册表；上传文件只落在本地临时目录。
"""
from __future__ import annotations

import os
import re
import sys
import tempfile
import traceback

import pandas as pd
from flask import Flask, Response, jsonify, request, send_file

from . import config
from .adapter import build_template
from .loader import DataFormatError
from .pipeline import analyze, probe_file, safe_filename
from .topics import TOPIC_LABELS

JOBS: dict = {}
FREEMAN: dict = {}          # job_id -> {"overview": 路径, "county": 路径}
ALLOWED_EXT = (".xlsx", ".xlsm", ".xls", ".csv")


def resource_path(rel: str) -> str:
    """兼容源码运行与 PyInstaller onefile（资源在 sys._MEIPASS）。"""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, rel)
    return os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), rel)


def default_work_root() -> str:
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    target = os.path.join(base, "output", "web_runs")
    try:
        os.makedirs(target, exist_ok=True)
        probe = os.path.join(target, ".write_test")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        return target
    except Exception:                                     # noqa: BLE001
        return os.path.join(tempfile.gettempdir(), "insurance_analyzer", "web")


class WebContext:
    def __init__(self, work_root: str | None = None, server_ref: dict | None = None):
        # 必须绝对化：Flask send_file 会以 app.root_path 解析相对路径，
        # 否则所有下载端点会找不到文件（FileNotFoundError）。
        self.work_root = os.path.abspath(work_root or default_work_root())
        os.makedirs(self.work_root, exist_ok=True)
        self.upload_dir = os.path.join(self.work_root, "uploads")
        os.makedirs(self.upload_dir, exist_ok=True)
        self.server_ref = server_ref if server_ref is not None else {}
        self.sample_path = resource_path(os.path.join("input", "market_data_202609.xlsx"))


def _save_upload(f, original: str, upload_dir: str) -> str:
    """保存上传文件；CSV 统一转成临时 xlsx，后续流程只处理 Excel。"""
    ext = os.path.splitext(original)[1].lower()
    if ext not in ALLOWED_EXT:
        raise DataFormatError(
            f"仅支持 {', '.join(ALLOWED_EXT)} 文件，当前为 {ext or '未知格式'}。")
    path = os.path.join(upload_dir,
                        safe_filename(f"{pd.Timestamp.now().value}_{original}"))
    f.save(path)
    if ext != ".csv":
        return path
    df = None
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            df = pd.read_csv(path, encoding=enc, low_memory=False)
            break
        except UnicodeDecodeError:
            continue
    if df is None:
        raise DataFormatError("CSV 编码无法识别，请另存为 UTF-8 或 GBK 后重试。")
    out = path + ".xlsx"
    df.to_excel(out, index=False, sheet_name="数据表")
    return out


def create_app(ctx: WebContext) -> Flask:
    app = Flask(__name__, static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024
    app.json.ensure_ascii = False

    @app.after_request
    def no_cache(resp):
        resp.headers["Cache-Control"] = "no-store"
        return resp

    # ------------------------------------------------------------ 页面
    @app.get("/")
    def index():
        p = resource_path(os.path.join("branch_web", "index.html"))
        try:
            with open(p, "r", encoding="utf-8") as f:
                html = f.read()
        except OSError:
            html = "<h1>前端页面缺失</h1><p>未找到 branch_web/index.html（" + p + "）</p>"
        return Response(html, mimetype="text/html; charset=utf-8")

    @app.get("/api/health")
    def health():
        return jsonify({"ok": True, "app": config.APP_NAME,
                        "version": config.APP_VERSION})

    @app.get("/api/config")
    def get_config():
        from .schema_registry import config_root
        return jsonify({
            "app_name": config.APP_NAME, "version": config.APP_VERSION,
            "me_code": config.ME_CODE, "me_name": config.ME_NAME,
            "peers": ",".join(config.PEER_CODES), "top_n": config.TOP_N,
            "categories": config.CATEGORIES,
            "topic_labels": TOPIC_LABELS,
            "sample_available": os.path.exists(ctx.sample_path),
            "work_root": ctx.work_root,
            "config_root": config_root(),
            "app_dir": (os.path.dirname(os.path.abspath(sys.executable))
                        if getattr(sys, "frozen", False)
                        else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),
        })

    # ------------------------------------------------------------ 模板 / 样例 / 探测
    @app.get("/api/template")
    def template():
        p = os.path.join(ctx.work_root, "标准输入模板.xlsx")
        build_template(p)
        return send_file(p, as_attachment=True, download_name="标准输入模板.xlsx")

    @app.get("/api/sample")
    def sample():
        if os.path.exists(ctx.sample_path):
            return send_file(ctx.sample_path, as_attachment=True,
                             download_name="market_data_202609_样例.xlsx")
        p = os.path.join(ctx.work_root, "标准输入模板.xlsx")
        build_template(p)
        return send_file(p, as_attachment=True, download_name="标准输入模板.xlsx")

    @app.post("/api/probe")
    def probe():
        """导入后、分析前：按列名结构探测可用专题（不读文件名）。"""
        try:
            if request.form.get("use_sample") in ("1", "true", "yes"):
                if not os.path.exists(ctx.sample_path):
                    return jsonify({"error": "内置样例不可用。"}), 400
                info = probe_file(ctx.sample_path)
            else:
                f = request.files.get("file")
                if f is None or not f.filename:
                    return jsonify({"error": "请先选择文件。"}), 400
                path = _save_upload(f, f.filename, ctx.upload_dir)
                info = probe_file(path)
                # 原始月报表内没有报告期字段，只能从文件名或「报告期」输入框补；
                # 两者都没有时提前提醒，避免生成「未标注_xxx」这种报告名。
                if (info.get("kind") == "c1_raw" and
                        not re.search(r"20\d{2}[-_]?\d{1,2}", f.filename)):
                    info["message"] += (
                        " 注意：原始月报表内无报告期，文件名也未含月份，"
                        "请在「步骤 2 报告期」填写（如 2026-09）。")
            info["ok"] = True
            return jsonify(info)
        except DataFormatError as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:                          # noqa: BLE001
            traceback.print_exc()
            return jsonify({"error": f"探测失败：{exc}"}), 500

    # ------------------------------------------------------------ 分析
    @app.post("/api/analyze")
    def do_analyze():
        try:
            use_sample = request.form.get("use_sample") in ("1", "true", "yes")
            c1_path = c3_path = None
            if use_sample:
                if not os.path.exists(ctx.sample_path):
                    return jsonify({"error": "内置样例数据不可用，请先上传文件。"}), 400
                input_path, original = ctx.sample_path, os.path.basename(ctx.sample_path)
            else:
                files = [f for f in request.files.getlist("file") if f.filename]
                if not files:
                    return jsonify({"error": "请先选择要导入的 Excel 文件。"}), 400
                saved = [_save_upload(f, f.filename, ctx.upload_dir) for f in files]
                # 识别 C1（分险种）/ C3（县支）；C1 作主表，C3 供 freeman 版页面
                for p in saved:
                    bn, up = os.path.basename(p), os.path.basename(p).upper()
                    if "C3" in up or "县支" in bn or "县区" in bn:
                        c3_path = p
                    elif "C1" in up or c1_path is None:
                        c1_path = p
                input_path = c1_path or saved[0]
                original = os.path.basename(input_path)

            me_code = (request.form.get("me_code") or config.ME_CODE).strip()
            me_name = (request.form.get("me_name") or config.ME_NAME).strip()
            peers_raw = request.form.get("peers") or ",".join(config.PEER_CODES)
            peers = [p.strip() for p in peers_raw.replace("，", ",").split(",") if p.strip()]
            try:
                top_n = int(request.form.get("top_n") or config.TOP_N)
            except ValueError:
                top_n = config.TOP_N
            month = (request.form.get("month") or "").strip() or None
            include_raw = request.form.get("include_raw") in ("1", "true", "yes")
            detail_raw = (request.form.get("detail_categories") or "").strip()
            detail = [x.strip() for x in detail_raw.replace("，", ",").split(",")
                      if x.strip()] or None
            topics = [x.strip() for x in
                      (request.form.get("topics") or "").replace("，", ",").split(",")
                      if x.strip()]

            result = analyze(input_path, out_dir=ctx.work_root,
                             me_code=me_code, me_name=me_name, peers=peers,
                             top_n=top_n, month=month,
                             detail_categories=detail, include_raw=include_raw,
                             topics=topics)
            JOBS[result.job_id] = result
            data = result.to_dict()
            data["work_dir"] = os.path.dirname(result.report_path)

            # freeman 版两页面（需 C1+C3）：从原始 Excel 直出，不依赖数据库
            if c3_path and not use_sample:
                try:
                    import freeman_excel
                    from datetime import datetime as _dt
                    mm = re.search(r"(20\d{6})", os.path.basename(input_path))
                    if mm:
                        fperiod = mm.group(1)
                    elif month:
                        fperiod = month.replace("-", "")
                    else:
                        fperiod = _dt.now().strftime("%Y%m")
                    fdir = os.path.join(ctx.work_root, result.job_id, "freeman")
                    fp1, fp2 = freeman_excel.generate(input_path, c3_path, fperiod, fdir)
                    FREEMAN[result.job_id] = {"overview": fp1, "county": fp2}
                    data["freeman"] = {
                        "overview": f"/api/download/{result.job_id}/freeman/overview?inline=1",
                        "county": f"/api/download/{result.job_id}/freeman/county?inline=1",
                    }
                except Exception as fe:  # noqa: BLE001
                    traceback.print_exc()
                    data["freeman_error"] = f"{type(fe).__name__}: {fe}"
            elif not use_sample:
                data["freeman_hint"] = "同时选择 C3 县支表即可生成 freeman 版两页面"
            return jsonify(data)
        except DataFormatError as exc:
            return jsonify({"error": str(exc)}), 400
        except FileNotFoundError as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:                          # noqa: BLE001
            traceback.print_exc()
            return jsonify({"error": f"分析失败：{exc}",
                            "detail": traceback.format_exc(limit=4)}), 500

    # ------------------------------------------------------------ 下载
    def _job(jid):
        return JOBS.get(jid)

    @app.get("/api/download/<jid>/report")
    def download_report(jid):
        r = _job(jid)
        if not r:
            return jsonify({"error": "任务不存在或已过期，请重新生成。"}), 404
        return send_file(r.report_path, as_attachment=True,
                         download_name=r.report_name)

    @app.get("/api/download/<jid>/sheets.zip")
    def download_zip(jid):
        r = _job(jid)
        if not r:
            return jsonify({"error": "任务不存在或已过期，请重新生成。"}), 404
        name = os.path.splitext(r.report_name)[0] + "_全部报告.zip"
        return send_file(r.zip_path, as_attachment=True, download_name=name)

    @app.get("/api/download/<jid>/sheet/<int:idx>.csv")
    def download_sheet(jid, idx):
        r = _job(jid)
        if not r:
            return jsonify({"error": "任务不存在或已过期，请重新生成。"}), 404
        paths = list(r.csv_paths.values())
        if idx < 0 or idx >= len(paths):
            return jsonify({"error": "分表序号不存在。"}), 404
        return send_file(paths[idx], as_attachment=True,
                         download_name=os.path.basename(paths[idx]))

    @app.get("/api/download/<jid>/topic/<key>/<kind>")
    def download_topic(jid, key, kind):
        r = _job(jid)
        if not r:
            return jsonify({"error": "任务不存在或已过期，请重新生成。"}), 404
        tr = next((t for t in r.topics if t.key == key), None)
        if tr is None or kind not in tr.files:
            return jsonify({"error": "专题报告不存在。"}), 404
        p = tr.files[kind]
        inline = request.args.get("inline") == "1" and kind == "html"
        # mimetype 不带 charset：Flask 会自动追加，避免 "; charset=utf-8; charset=utf-8"
        return send_file(p, as_attachment=not inline,
                         mimetype="text/html" if kind == "html" else None,
                         download_name=os.path.basename(p))

    @app.get("/api/download/<jid>/freeman/<kind>")
    def download_freeman(jid, kind):
        """freeman 版两个手机版页面（overview=单月全览 / county=县区查询）。"""
        p = (FREEMAN.get(jid) or {}).get(kind)
        if not p or not os.path.exists(p):
            return jsonify({"error": "freeman 页面不存在，请同时上传 C1 与 C3 后重新分析。"}), 404
        inline = request.args.get("inline") == "1"
        return send_file(p, as_attachment=not inline, mimetype="text/html",
                         download_name=os.path.basename(p))

    @app.get("/api/jobs")
    def jobs():
        return jsonify([{"job_id": r.job_id, "source_name": r.source_name,
                         "report_month": r.report_month, "created_at": r.created_at,
                         "report_name": r.report_name,
                         "topics": [t.key for t in r.topics]}
                        for r in JOBS.values()])

    # ------------------------------------------------------------ AI 智能适配 / 外置规则
    def _ai_input_path() -> str:
        if request.form.get("use_sample") in ("1", "true", "yes"):
            if not os.path.exists(ctx.sample_path):
                raise DataFormatError("内置样例不可用。")
            return ctx.sample_path
        f = request.files.get("file")
        if f is None or not f.filename:
            raise DataFormatError("请先选择要诊断的 Excel 文件。")
        return _save_upload(f, f.filename, ctx.upload_dir)

    @app.get("/api/ai/status")
    def ai_status():
        from .schema_registry import list_schemas, public_ai_config
        sch = list_schemas()
        return jsonify({
            "ok": True, "config": public_ai_config(),
            "schema_count": len(sch),
            "external_count": sum(1 for s in sch if not s.get("builtin")),
        })

    @app.post("/api/ai/config")
    def ai_config_save():
        from .schema_registry import save_ai_config
        body = request.get_json(silent=True) or request.form.to_dict() or {}
        cfg = save_ai_config(body)
        from .schema_registry import public_ai_config
        return jsonify({"ok": True, "config": public_ai_config()})

    @app.post("/api/ai/test")
    def ai_test():
        from .ai_bridge import test_connection
        body = request.get_json(silent=True) or {}
        cfg = None
        if body:
            from .schema_registry import load_ai_config
            cfg = load_ai_config()
            if body.get("mode"):
                cfg["mode"] = str(body["mode"])
            cfg["openai"] = dict(cfg.get("openai") or {})
            for k in ("base_url", "model", "timeout"):
                if body.get(k):
                    cfg["openai"][k] = body[k]
            if body.get("api_key") and body["api_key"] != "******":
                cfg["openai"]["api_key"] = body["api_key"]
        r = test_connection(cfg)
        return jsonify(r) if r.get("ok") else (jsonify(r), 400)

    @app.post("/api/ai/diagnose")
    def ai_diagnose():
        """结构诊断 + WorkBuddy 提示词 + 文件握手（不联网）。"""
        from .ai_bridge import build_prompt, diagnose, write_handshake
        try:
            p = _ai_input_path()
            redact = request.form.get("redact", "1") not in ("0", "false", "no")
            diag = diagnose(p, redact=redact)
            prompt = build_prompt(diag)
            files = write_handshake(diag, prompt)
            return jsonify({"ok": True, "diag": diag, "prompt": prompt,
                            "files": files, "probe": diag.get("current_probe", {})})
        except (DataFormatError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:                          # noqa: BLE001
            traceback.print_exc()
            return jsonify({"error": "诊断失败：%s" % exc}), 500

    @app.post("/api/ai/auto")
    def ai_auto():
        """OpenAI 兼容智能体自动配置（只有点这个按钮才会联网）。"""
        from .ai_bridge import auto_configure
        try:
            p = _ai_input_path()
            return jsonify(auto_configure(p))
        except (DataFormatError, ValueError) as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:                          # noqa: BLE001
            traceback.print_exc()
            return jsonify({"error": "AI 自动配置失败：%s" % exc}), 500

    @app.post("/api/ai/handshake/import")
    def ai_handshake_import():
        from .ai_bridge import import_responses
        return jsonify(import_responses())

    @app.get("/api/schemas")
    def schemas_list():
        from .schema_registry import list_schemas
        return jsonify({"ok": True, "schemas": list_schemas()})

    @app.get("/api/schemas/<sid>")
    def schema_get(sid):
        from .schema_registry import list_schemas
        for s in list_schemas():
            if s.get("schema_id") == sid:
                return jsonify({"ok": True, "schema": s})
        return jsonify({"error": "规则不存在。"}), 404

    @app.post("/api/schemas")
    def schema_add():
        """导入规则 JSON：支持 {text:"..."} 或 {schema:{...}} 或 raw body。"""
        from .ai_bridge import extract_json
        from .schema_registry import save_schema
        try:
            body = request.get_json(silent=True)
            if body is None:
                obj = extract_json(request.get_data(as_text=True))
            elif isinstance(body, dict) and "text" in body:
                obj = extract_json(str(body["text"]))
            elif isinstance(body, dict) and "schema" in body:
                obj = body["schema"]
            else:
                obj = body
            if isinstance(obj, dict) and obj.get("no_rule_needed"):
                return jsonify({"ok": True, "no_rule_needed": True,
                                "reason": obj.get("reason", "无需新增规则")})
            src = "manual"
            if isinstance(request.get_json(silent=True), dict):
                src = str(request.get_json(silent=True).get("source") or "manual")
            sch = save_schema(obj, source=src)
            from .schema_registry import public_ai_config
            return jsonify({"ok": True, "schema": sch,
                            "config": public_ai_config()})
        except (ValueError, TypeError) as exc:
            return jsonify({"error": str(exc)}), 400
        except Exception as exc:                          # noqa: BLE001
            return jsonify({"error": "规则导入失败：%s" % exc}), 500

    @app.delete("/api/schemas/<sid>")
    def schema_delete(sid):
        from .schema_registry import delete_schema
        if delete_schema(sid):
            return jsonify({"ok": True, "deleted": sid})
        return jsonify({"error": "内置规则不可删除，或规则不存在。"}), 404

    # ------------------------------------------------------------ 退出
    @app.post("/api/shutdown")
    def shutdown():
        srv = ctx.server_ref.get("server")
        if srv is None:
            return jsonify({"error": "当前为开发模式，请在控制台按 Ctrl+C 退出。"}), 400
        import threading
        threading.Timer(0.6, srv.shutdown).start()
        return jsonify({"ok": True, "message": "程序即将退出，可关闭本窗口。"})

    return app
