# -*- coding: utf-8 -*-
"""云端静态服务入口（用于「发布为应用」/ CloudStudio 等托管环境）。

与 serve.py 的区别（本地版请继续用 serve.py）：
- 监听 PORT 环境变量指定的端口，绑定 0.0.0.0（托管平台硬性要求）
- 不自动打开浏览器、不探测空闲端口
- 同样显式注册 .wasm / .ttf / .whl 等关键 MIME，保证 Pyodide 能以
  WebAssembly.instantiateStreaming 流式实例化（失败虽会回退，但慢且多告警）

用法：PORT=3000 python serve_cloud.py
"""
import functools
import mimetypes
import os
import sys
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

# 显式注册关键 MIME：容器镜像里 /etc/mime.types 不保证包含这些类型，
# SimpleHTTPRequestHandler 遇到未知扩展会一律回 application/octet-stream
mimetypes.add_type("application/wasm", ".wasm")
mimetypes.add_type("font/ttf", ".ttf")
mimetypes.add_type("font/otf", ".otf")
mimetypes.add_type("font/woff2", ".woff2")
mimetypes.add_type(
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".docx"
)
mimetypes.add_type("application/octet-stream", ".whl")
mimetypes.add_type("application/manifest+json", ".webmanifest")

_ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(_ROOT, "py"))
import ai_proxy  # noqa: E402

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


class StaticHandler(SimpleHTTPRequestHandler):
    """静态资源处理：静态资源长缓存，入口与 SW 禁缓存。

    显式启用 HTTP/1.1 keep-alive：首屏要连续取 wasm + stdlib + 多个 wheel，
    HTTP/1.0 每请求一连接会显著拖慢加载（SimpleHTTPRequestHandler 会正确
    发送 Content-Length，故 HTTP/1.1 是安全的）。

    对外最小暴露面（仅供托管环境，本地用 serve.py）：
    - 禁用目录列表，避免通过 /py/、/js/ 枚举整棵文件树；
    - 屏蔽站点根目录下的运维/文档文件，它们不是站点运行必需，不应对外提供。
      （注意只拦根目录一级：py/backend 下同名 .py 是引擎运行时必需，必须放行。）
    """

    protocol_version = "HTTP/1.1"

    # 站点根目录下不对外提供的文件（仅文件名单，不含子目录）
    BLOCKED_ROOT_FILES = {
        "serve.py",           # 本地服务脚本
        "serve_cloud.py",     # 本文件自身：云端服务端实现
        "server.js",          # 本地 Node 兜底服务
        "启动离线版.bat",      # Windows 一键启动
        "README-PWA.md",      # 开发/交付文档
        "ai.env",             # 离线版 AI 配置（若使用），绝不对外提供
    }

    # ------------------------------------------------------------------
    # 安全响应头（2026-09-12 新增）
    #
    # 放在 end_headers() 注入：所有响应（200 静态资源 / 404 / 错误页）最终都要
    # 经过这里，注入一次即全站生效，且完全不动业务代码。
    #
    # 为什么由服务端补：托管网关默认不注入任何安全头（实测两站全缺），
    # 但实测确认**源站自定义响应头可完整穿透网关**（Cache-Control 等均原样到达），
    # 因此这几项可以自助补齐，不必等平台。
    #
    # 逐项依据：
    #   X-Content-Type-Options : 本站 Content-Type 全部显式正确
    #                            （.wasm/.ttf/.whl/.docx 已在下方注册），可安全启用。
    #   Referrer-Policy        : 全站请求均为同源相对路径、零外部 URL，直接不外发 Referer。
    #   Permissions-Policy     : 应用为纯 DOM + WASM，不调用任何设备/权限 API
    #                            （已全文扫描确认），故显式关闭；未列出的能力保持浏览器默认。
    #   CSP (Report-Only)      : 只观察、不拦截，因此**不会破坏页面**。用于零风险收集
    #                            真实违规；确认无违规后再改成强制策略。
    # ------------------------------------------------------------------
    SECURITY_HEADERS = (
        ("X-Content-Type-Options", "nosniff"),
        ("Referrer-Policy", "no-referrer"),
        (
            "Permissions-Policy",
            "accelerometer=(), autoplay=(), camera=(), display-capture=(), "
            "encrypted-media=(), fullscreen=(), geolocation=(), gyroscope=(), "
            "magnetometer=(), microphone=(), midi=(), payment=(), "
            "picture-in-picture=(), publickey-credentials-get=(), "
            "screen-wake-lock=(), usb=(), xr-spatial-tracking=()",
        ),
    )

    # CSP 观察期策略（Content-Security-Policy-Report-Only：任何情况下都不拦截请求）
    #
    # ⚠️ 维护注意：script-src 里的哈希对应 index.html 末尾那段内联 Service Worker
    #    注册脚本。一旦 index.html 被修改，哈希即失效（Report-Only 下只会多出告警，
    #    不会影响功能，但仍应重算）。重算方式见 README-PWA.md §8；更彻底的方案是把
    #    该内联脚本外置成独立 .js，从根上免维护。
    #    这里同时给出 CRLF 与 LF 两个哈希：CSP 规范按解析器归一化后的文本（LF）计算，
    #    但不同工具链产出的行尾不同，两个都列上可确保策略始终命中（任一匹配即通过）。
    CSP_REPORT_ONLY = (
        "default-src 'self'; "
        "base-uri 'none'; "
        "object-src 'none'; "
        "frame-ancestors 'none'; "
        "form-action 'self'; "
        "script-src 'self' 'wasm-unsafe-eval' "
        "'sha256-N2stdI0jqNn18sJ/ebHjb7/JP8BqlOxcUaFwDniYvwU=' "
        "'sha256-gP9rwy1IrqEa+RlF1Z+LXXk980Bf8NbHdB2aIFiY9Qk='; "
        "style-src 'self'; "
        "img-src 'self' data: blob:; "
        "font-src 'self'; "
        "connect-src 'self'; "
        "worker-src 'self' blob:; "
        "child-src 'self' blob:; "
        "manifest-src 'self'; "
        "media-src 'self' blob:"
    )

    def list_directory(self, path):
        """禁用目录列表：无 index.html 的目录一律 404，不再列出文件清单。"""
        self.send_error(404, "Not Found")
        return None

    def send_head(self):
        """拦截根目录下的运维文件；先规范化路径，防止 /./ 或 // 形式绕过。"""
        try:
            fs_path = os.path.normpath(super().translate_path(self.path))
            root = os.path.normpath(self.directory)
            if os.path.dirname(fs_path) == root and os.path.basename(fs_path) in self.BLOCKED_ROOT_FILES:
                self.send_error(404, "Not Found")
                return None
        except Exception:
            pass
        return super().send_head()

    def do_POST(self):
        if not ai_proxy.handle_post(self):
            self.send_error(404, "Not Found")

    def send_response(self, code, message=None):
        """记录状态码：end_headers() 需要据此区分成功响应与错误响应。

        BaseHTTPRequestHandler 的 send_response_only() 不保存状态码，若只看路径
        决定缓存策略，会给 404（如屏蔽名单命中、文件不存在）也打上 7 天长缓存，
        进而被 CDN 长期缓存——这正是 2026-09-12 观测到的缓存翻动成因。
        """
        self._status_code = code
        return super().send_response(code, message)

    def end_headers(self):
        path = self.path.split("?")[0]
        # 错误响应一律不缓存：既避免 CDN 缓存 404，也保证屏蔽规则即时生效
        if (getattr(self, "_status_code", 200) >= 400 or path in ("/", "") or path.startswith("/__ai/")
                or path.endswith((".html", "sw.js"))):
            self.send_header("Cache-Control", "no-cache, no-store, must-revalidate")
        else:
            # pyodide 运行时 / 轮子 / 字体 版本固定，可放心长缓存
            self.send_header("Cache-Control", "public, max-age=604800")
        # 安全头：对所有响应统一注入（含 404 与错误页）
        for name, value in self.SECURITY_HEADERS:
            self.send_header(name, value)
        self.send_header("Content-Security-Policy-Report-Only", self.CSP_REPORT_ONLY)
        super().end_headers()

    def log_message(self, fmt, *args):
        sys.stderr.write("%s - %s\n" % (self.address_string(), fmt % args))


def main():
    port = int(os.environ.get("PORT", "3000"))
    root = os.path.dirname(os.path.abspath(__file__))
    os.chdir(root)
    handler = functools.partial(StaticHandler, directory=root)
    httpd = ThreadingHTTPServer(("0.0.0.0", port), handler)
    print("静态站点根目录: %s" % root, flush=True)
    print("监听 0.0.0.0:%d" % port, flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except EOFError:
        pass
