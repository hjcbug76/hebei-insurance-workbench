# AI生成
# -*- coding: utf-8 -*-
"""四模块工作台生成器（源码可读版 + 源码混淆版）。

四个模块：行业总览（省+地市，三险对比 + 安责险单独）/ 县支分析（三险）/ 车险承保 / 车险理赔。
首屏为「工作台首页」：本期概览 + 四模块快捷入口卡片；点卡片或顶部导航进入对应报告 iframe。
样式沿用「微信分享版」：米白底 / 深蓝 / 金色，不区分桌面与手机。

产物：
    工作台_明文版.html             源码可读、有缩进注释
    工作台.html                    源码压缩 + javascript-obfuscator 高强度混淆，禁复制/另存/开发者工具
    工作台_单文件版_明文版.html     同上，四报告 base64 内嵌
    工作台_单文件版.html           同上，混淆版单文件
"""
from __future__ import annotations

import os

ROOT = os.path.dirname(os.path.abspath(__file__))

# 模块定义：id, 名称, 图标字, 默认报告(相对 output/YYYYMM/), 子报告列表
MODULES = [
    {
        "id": "ind", "name": "行业总览", "icon": "行",
        "desc": "省 / 地市三险对比，安责险专题",
        "subs": [("河北财险单月全览", "branch/freeman/河北财险单月全览_{p}.html")],
    },
    {
        "id": "cty", "name": "县支分析", "icon": "县",
        "desc": "160 县区 × 45 主体三险查询",
        "subs": [("三险县区查询", "branch/freeman/三险县区查询_{p}.html")],
    },
    {
        "id": "uw", "name": "车险承保", "icon": "承",
        "desc": "承保深度分析与经营速览",
        "subs": [("承保报告", "underwriting/车险承保深度分析报告_手机版.html")],
    },
    {
        "id": "cl", "name": "车险理赔", "icon": "理",
        "desc": "理赔专项分析与驱动拆解",
        # 2026-12-04 壳重建：理赔入口由 11/23 旧版（24KB）改为 12/3 上会版双轨协同版（58KB）
        "subs": [("理赔报告", "claims/车险理赔深入分析_双轨协同版_{p}.html")],
    },
]

CSS = """
:root{--bg:#FBFAF7;--bg2:#F2F0EA;--ink:#1B1B1B;--muted:#6E6A62;--rule:#DAD6CC;
--accent:#1F3864;--accent2:#B8860B}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html,body{margin:0;height:100%;background:var(--bg);color:var(--ink);
font-family:"PingFang SC","Microsoft YaHei","Source Han Sans SC",Arial,sans-serif}
body{display:flex;flex-direction:column;overflow:hidden}
.wb-top{flex:none;background:var(--accent);color:#fff;
padding:calc(11px + env(safe-area-inset-top)) 14px 10px;box-shadow:0 2px 8px rgba(0,0,0,.16)}
.wb-top .t{font-size:16px;font-weight:700;letter-spacing:.02em}
.wb-top .s{font-size:11px;opacity:.82;margin-top:3px}
.wb-nav{flex:none;display:flex;background:#fff;border-bottom:1px solid var(--rule);
overflow-x:auto;-webkit-overflow-scrolling:touch}
.wb-nav .nv{flex:1;min-width:72px;border:0;background:none;font-family:inherit;cursor:pointer;
padding:9px 4px 8px;color:var(--muted);font-size:12px;display:flex;flex-direction:column;
align-items:center;gap:3px;white-space:nowrap}
.wb-nav .nv .ic{width:26px;height:26px;border-radius:7px;background:var(--bg2);
color:var(--muted);display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:700}
.wb-nav .nv.on{color:var(--accent);font-weight:700}
.wb-nav .nv.on .ic{background:var(--accent);color:#fff}
.subbar{flex:none;display:flex;gap:6px;padding:8px 12px 0;overflow-x:auto;background:var(--bg)}
.subbar .sb{flex:none;border:1px solid var(--rule);background:#fff;color:var(--muted);
padding:5px 13px;border-radius:14px;font-size:12px;font-weight:600;cursor:pointer}
.subbar .sb.on{background:var(--accent2);border-color:var(--accent2);color:#fff}
/* 首屏首页：本期概览 + 四模块快捷入口 */
.home{flex:1;min-height:0;overflow:auto;padding:14px 12px 24px}
.home-hero{background:linear-gradient(135deg,#1F3864,#2E5390);color:#fff;border-radius:10px;
padding:16px 15px;box-shadow:0 3px 10px rgba(31,56,100,.16)}
.home-hero .h{font-size:17px;font-weight:700}
.home-hero .p{font-size:12px;opacity:.86;margin-top:5px;line-height:1.6}
.home-meta{display:flex;gap:8px;margin:12px 0}
.home-meta div{flex:1;background:#fff;border:1px solid var(--rule);border-radius:8px;
padding:10px 8px;text-align:center}
.home-meta b{display:block;font-size:10px;color:var(--muted);font-weight:600}
.home-meta span{display:block;font-size:14px;color:var(--accent);font-weight:700;margin-top:4px}
.home-h{font-size:13px;font-weight:700;color:var(--ink);margin:16px 2px 10px;
padding-left:9px;border-left:3px solid var(--accent2)}
.cards{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}
.card{position:relative;text-align:left;border:1px solid var(--rule);background:#fff;border-radius:10px;
padding:13px 12px 12px;cursor:pointer;font-family:inherit;box-shadow:0 1px 4px rgba(0,0,0,.04)}
.card:active{transform:translateY(1px)}
.card .ci{width:30px;height:30px;border-radius:8px;background:var(--bg2);color:var(--accent);
display:flex;align-items:center;justify-content:center;font-size:14px;font-weight:700}
.card .ct{display:block;font-size:14px;font-weight:700;margin-top:9px;color:var(--ink)}
.card .cd{display:block;font-size:11px;color:var(--muted);margin-top:4px;line-height:1.5;min-height:32px}
.card .go{display:block;font-size:11px;color:var(--accent2);font-weight:700;margin-top:7px}
.home-tip{margin-top:16px;font-size:11px;color:var(--muted);line-height:1.7;
background:var(--bg2);border-radius:8px;padding:10px 12px}
.frame-wrap{flex:1;min-height:0;padding:8px 12px 16px;display:none}
iframe{width:100%;height:100%;border:1px solid var(--rule);background:#fff;border-radius:3px}
@media(max-width:360px){.cards{grid-template-columns:1fr}}
@media print{body{overflow:visible}.wb-top,.wb-nav,.subbar{display:none}
.home,.frame-wrap{display:block;height:auto;overflow:visible;padding:0}iframe{border:0}}
"""

# 源码保护：事件拦截（混淆版注入，执行时一并 base64 编码）
GUARD_CSS = """
*{user-select:none;-webkit-user-select:none;-webkit-touch-callout:none}
"""
GUARD_JS = r"""
(function(){
  function no(){return false}
  document.addEventListener('contextmenu',no);
  document.addEventListener('selectstart',no);
  document.addEventListener('dragstart',no);
  document.addEventListener('auxclick',no);
  document.addEventListener('copy',function(e){e.preventDefault();if(window.__tip)window.__tip()});
  document.addEventListener('paste',no);
  document.addEventListener('keydown',function(e){
    var k=e.keyCode||e.which, c=e.ctrlKey||e.metaKey;
    if(k===123||(c&&e.shiftKey&&k===73)||(c&&k===65)||(c&&k===85)||
       (c&&k===83)||(c&&k===80)||(c&&k===67)||(c&&k===74)){
      e.preventDefault(); if(window.__tip)window.__tip();
    }
  });
  var tip=document.createElement('div');
  tip.style.cssText='position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:#1F3864;color:#fff;padding:8px 16px;border-radius:4px;font-size:12px;z-index:999;display:none;box-shadow:0 3px 12px rgba(0,0,0,.25)';
  tip.textContent='内部资料，仅供查看，禁止复制 / 另存 / 查看源码';
  document.body.appendChild(tip);
  window.__tip=function(){tip.style.display='block';clearTimeout(window.__tt);window.__tt=setTimeout(function(){tip.style.display='none'},1800)};
})();
"""


def _subbar(mod, period):
    out = []
    for i, (label, path) in enumerate(mod["subs"]):
        p = path.replace("{p}", period)
        out.append(f'<button class="sb{" on" if i==0 else ""}" data-src="{p}">{label}</button>')
    return "".join(out)


def _home_html(period: str) -> str:
    """首屏概览：本期信息 + 四模块快捷入口卡片。"""
    cards = "".join(
        f'<button class="card" data-go="{m["id"]}">'
        f'<span class="ci">{m["icon"]}</span>'
        f'<span class="ct">{m["name"]}</span>'
        f'<span class="cd">{m["desc"]}</span>'
        f'<span class="go">进入报告 ›</span></button>'
        for m in MODULES)
    return (
        f"<div class='home' id='home'>"
        f"<div class='home-hero'><div class='h'>河北财险行业分析 · 本期总览</div>"
        f"<div class='p'>{period} 期数据已就绪，覆盖行业总览、县支分析、车险承保、车险理赔四大模块。"
        f"选择下方模块即可查看完整分析。</div></div>"
        f"<div class='home-meta'>"
        f"<div><b>数据期</b><span>{period}</span></div>"
        f"<div><b>分析模块</b><span>4 个</span></div>"
        f"<div><b>数据存放</b><span>本机离线</span></div>"
        f"</div>"
        f"<div class='home-h'>模块快捷入口</div>"
        f"<div class='cards'>{cards}</div>"
        f"<div class='home-tip'>点击卡片或顶部导航进入对应模块；报告更新后工作台自动同步。"
        f"数据仅存本机，不联网上传。</div>"
        f"</div>"
    )


def _embedded_payload(outdir: str, period: str) -> dict:
    """读取四个子报告正文，base64 编码为「相对路径→内容」扁平映射，供 srcdoc 内嵌。"""
    import base64
    payload = {}
    for mod in MODULES:
        for _, path in mod["subs"]:
            rel = path.replace("{p}", period)
            fp = os.path.join(outdir, rel)
            with open(fp, "rb") as f:
                payload[rel] = base64.b64encode(f.read()).decode("ascii")
    return payload


def _raw_script(guard: bool) -> str:
    """工作台交互脚本 +（保护版的）事件拦截，返回未混淆源码。"""
    main = r"""
(function(){
  var frame=document.getElementById('frame');
  var nav=document.getElementById('nav');
  var home=document.getElementById('home');
  var wrap=document.getElementById('frame-wrap');
  var payloadEl=document.getElementById('wb-payload');
  var payload=payloadEl?JSON.parse(payloadEl.textContent):null;
  // 自包含版：base64 解码为 UTF-8 HTML 喂给 srcdoc；否则走相对路径 src
  function load(rel){
    if(payload && payload[rel]){
      var bin=atob(payload[rel]);
      var bytes=new Uint8Array(bin.length);
      for(var i=0;i<bin.length;i++) bytes[i]=bin.charCodeAt(i);
      frame.srcdoc=new TextDecoder('utf-8').decode(bytes);
    }else{
      frame.srcdoc=''; frame.src=rel;
    }
  }
  function show(mod){
    var bs=nav.querySelectorAll('.nv');
    for(var i=0;i<bs.length;i++) bs[i].classList.toggle('on',bs[i].dataset.mod===mod);
    document.querySelectorAll('.subbar').forEach(function(s){s.style.display='none'});
    if(mod==='home'){home.style.display='block';wrap.style.display='none';return}
    home.style.display='none';wrap.style.display='block';
    var sb=document.getElementById('sub-'+mod);
    if(sb){sb.style.display='flex';var b=sb.querySelector('.sb');if(b)load(b.dataset.src)}
  }
  nav.addEventListener('click',function(e){
    var b=e.target.closest('.nv'); if(!b)return; show(b.dataset.mod);
  });
  home.addEventListener('click',function(e){
    var c=e.target.closest('.card'); if(!c)return; show(c.dataset.go);
  });
  document.querySelectorAll('.subbar').forEach(function(bar){
    bar.addEventListener('click',function(e){
      var b=e.target.closest('.sb'); if(!b)return;
      bar.querySelectorAll('.sb').forEach(function(x){x.classList.remove('on')});
      b.classList.add('on'); load(b.dataset.src);
    });
  });
  // 首页为默认视图，不预加载 iframe
})();
"""
    return main + (GUARD_JS if guard else "")


def _obfuscate_script(js: str) -> str:
    """调用 Node 侧 javascript-obfuscator 做高强度混淆；失败则抛出，不静默降级。"""
    import subprocess
    import tempfile

    script = os.path.join(ROOT, "obfuscate_workbench.js")
    if not os.path.exists(script):
        raise RuntimeError("缺少 obfuscate_workbench.js，保护版无法生成")
    fd_in, in_path = tempfile.mkstemp(suffix=".js", prefix="wb_js_in_")
    fd_out, out_path = tempfile.mkstemp(suffix=".js", prefix="wb_js_out_")
    os.close(fd_in)
    os.close(fd_out)
    try:
        with open(in_path, "w", encoding="utf-8") as f:
            f.write(js)
        r = subprocess.run(["node", script, in_path, out_path],
                           capture_output=True, text=True, timeout=120)
        if r.returncode != 0:
            raise RuntimeError(f"混淆失败: {r.stderr.strip()}")
        with open(out_path, encoding="utf-8") as f:
            return f.read()
    finally:
        for p in (in_path, out_path):
            if os.path.exists(p):
                os.remove(p)


def build_html(period: str, guard: bool = False, outdir: str | None = None,
               script: str | None = None) -> str:
    """outdir 不为 None 时生成自包含单文件版：子报告 base64 内嵌、iframe 用 srcdoc 加载。
    script 为最终写入的 JS（明文版传未混淆源码/None，保护版传混淆后代码）。
    """
    standalone = outdir is not None
    if standalone:
        payload = _embedded_payload(outdir, period)
        import json
        payload_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    else:
        payload_json = ""

    nav = (
        '<button class="nv on" data-mod="home"><span class="ic">总</span><span>工作台首页</span></button>'
        + "".join(
            f'<button class="nv" data-mod="{m["id"]}">'
            f'<span class="ic">{m["icon"]}</span><span>{m["name"]}</span></button>'
            for m in MODULES))
    subbars = "".join(
        f'<div class="subbar" id="sub-{m["id"]}" style="display:none">'
        f'{_subbar(m, period)}</div>'
        for m in MODULES)
    css = CSS + (GUARD_CSS if guard else "")
    js_final = script if script is not None else _raw_script(guard)
    if standalone:
        embed_data = f"<script type='application/json' id='wb-payload'>{payload_json}</script>"
    else:
        embed_data = ""

    return f"""<!DOCTYPE html><html lang='zh-CN'><head><meta charset='UTF-8'>
<meta name='viewport' content='width=device-width,initial-scale=1.0,viewport-fit=cover'>
<title>{period} 河北财险行业分析工作台</title>
<style>{css}</style></head><body>
<div class='wb-top'><div class='t'>河北财险行业分析工作台</div>
<div class='s'>{period} · 行业总览 / 县支 / 承保 / 理赔 ｜ 单机离线，数据仅存本机</div></div>
<div class='wb-nav' id='nav'>{nav}</div>
{subbars}
{embed_data}
{_home_html(period)}
<div class='frame-wrap' id='frame-wrap'><iframe id='frame' title='报告'></iframe></div>
<script>{js_final}</script></body></html>"""


def _harden(html: str) -> str:
    """源码保护版：压缩 HTML/CSS（脚本已在 build_html 阶段高强度混淆，此处保持原样）。

    payload 的 <script type='application/json'> 带属性，不会被误改。
    """
    import re

    # 先暂存带属性的 script 段（payload）与混淆脚本，压缩时不动它们
    keep = []

    def stash(m):
        keep.append(m.group(0))
        return f"\x00KEEP{len(keep)-1}\x00"

    html = re.sub(r"<script[^>]*>.*?</script>", stash, html, flags=re.S)
    html = re.sub(r"<!--.*?-->", "", html, flags=re.S)
    html = re.sub(r">\s+<", "><", html)
    html = re.sub(r"\s*\n\s*", "", html)
    for i, seg in enumerate(keep):
        html = html.replace(f"\x00KEEP{i}\x00", seg)
    return html


def build(outdir: str, period: str, plain_name="工作台_明文版.html", guard_name="工作台.html",
          standalone=True):
    """生成两版外壳（iframe 相对路径）+ 可选两版自包含单文件（srcdoc 内嵌）。

    外壳版：小体积、报告更新自动同步，适合本机 output/YYYYMM/ 内使用。
    单文件版：把四个子报告 base64 内嵌进一个 HTML，拷到任何地方都能看，
              适合对外分享 / 微信发送 / 离线归档；子报告更新后需重新生成。
    """
    os.makedirs(outdir, exist_ok=True)
    # 保护版脚本只混淆一次，外壳版与单文件版复用（产出的 JS 与期号无关）
    obf_js = _obfuscate_script(_raw_script(guard=True))
    p_plain = os.path.join(outdir, plain_name)
    p_guard = os.path.join(outdir, guard_name)
    with open(p_plain, "w", encoding="utf-8") as f:
        f.write(build_html(period, guard=False))
    with open(p_guard, "w", encoding="utf-8") as f:
        f.write(_harden(build_html(period, guard=True, script=obf_js)))

    made = [p_plain, p_guard]
    if standalone:
        single_plain = os.path.join(outdir, "工作台_单文件版_明文版.html")
        single_guard = os.path.join(outdir, "工作台_单文件版.html")
        with open(single_plain, "w", encoding="utf-8") as f:
            f.write(build_html(period, guard=False, outdir=outdir))
        with open(single_guard, "w", encoding="utf-8") as f:
            f.write(_harden(build_html(period, guard=True, outdir=outdir, script=obf_js)))
        made += [single_plain, single_guard]
    return made


def main():
    import argparse
    ap = argparse.ArgumentParser(description="四模块工作台生成器（外壳版 + 自包含单文件版）")
    ap.add_argument("--outdir", required=True, help="output/YYYYMM 目录")
    ap.add_argument("--period", required=True, help="期号 YYYYMM（报告文件名用）")
    ap.add_argument("--no-standalone", action="store_true", help="只生成外壳版，不生成自包含单文件版")
    a = ap.parse_args()
    for p in build(a.outdir, a.period, standalone=not a.no_standalone):
        print(os.path.basename(p), "←", os.path.getsize(p), "bytes")


if __name__ == "__main__":
    main()
