# -*- coding: utf-8 -*-
"""离线版「选择正文 AI 重写」同源代理（serve.py / serve_cloud.py 共用，仅标准库）。

浏览器内 Pyodide 读不到桌面版 backend/.env，且直连 AI 网关受 CORS 限制；
改由静态服务进程代调 AI：POST /__ai/chat  {mode, text}
  -> 200 {"status": "ok", "text": "..."} / 400 {"error": "..."}

配置读取优先级（非空值覆盖）：系统环境变量 < 报告编制小助手/backend/.env < pwa/ai.env。
pwa/ai.env 仅供服务端读取：serve_cloud 已屏蔽该路径，serve.py 对 /ai.env 直接 404，勿提交 git。
"""
import json
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))       # pwa/py
_PWA = os.path.dirname(_HERE)                            # pwa
_BACKEND = os.path.join(_HERE, "backend")
_CONFIG_FILES = (os.path.join(os.path.dirname(_PWA), "backend", ".env"),
                 os.path.join(_PWA, "ai.env"))
_MAX_BODY = 1000000


def _ai_edit():
    if _BACKEND not in sys.path:
        sys.path.insert(0, _BACKEND)
    import ai_edit
    for path in _CONFIG_FILES:
        if os.path.isfile(path):
            ai_edit._ENV_PATH = path   # 依次覆盖：ai.env 存在时以它为准
    return ai_edit


def handle(mode, text):
    """返回 (ok, msg)，语义同 ai_edit.ai_text；未配置时给出离线版对应的配置位置。"""
    try:
        m = _ai_edit()
        cfg = m._load_cfg()
        if not (cfg["AI_BASE_URL"] and cfg["AI_API_KEY"] and cfg["AI_MODEL"]):
            return False, ("AI 服务未配置：请在 pwa/ai.env、部署环境变量或桌面版 backend/.env "
                           "填写 AI_BASE_URL / AI_API_KEY / AI_MODEL 后重试（配置每次请求现读，无需重启）")
        return m.ai_text(str(mode or "rewrite"), str(text or ""))
    except Exception as e:
        return False, "AI 代理异常：%s" % e


def _send(handler, code, obj):
    out = json.dumps(obj, ensure_ascii=False).encode("utf-8")
    handler.send_response(code)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(out)))
    handler.end_headers()
    handler.wfile.write(out)


def handle_post(handler):
    """供 do_POST 调用：路径是 /__ai/chat 则处理并返回 True。

    先读掉请求体再判断路径：非本接口的 POST 走 send_error 404 时，连接上若还有
    未读数据会被系统直接 RST，浏览器拿不到干净的 404。
    """
    try:
        n = int(handler.headers.get("Content-Length") or 0)
    except ValueError:
        n = 0
    body = handler.rfile.read(min(n, _MAX_BODY)) if n > 0 else b""
    if handler.path.split("?")[0] != "/__ai/chat":
        return False
    if n > _MAX_BODY:
        _send(handler, 413, {"error": "请求内容过大"})
        return True
    try:
        data = json.loads(body.decode("utf-8") or "{}")
    except (ValueError, UnicodeDecodeError):
        _send(handler, 400, {"error": "请求格式错误"})
        return True
    ok, msg = handle(data.get("mode"), data.get("text"))
    if ok:
        _send(handler, 200, {"status": "ok", "text": msg})
    else:
        _send(handler, 400, {"error": msg})
    return True
