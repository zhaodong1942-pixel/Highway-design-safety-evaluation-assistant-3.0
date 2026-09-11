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
    """

    protocol_version = "HTTP/1.1"

    def end_headers(self):
        path = self.path.split("?")[0]
        if path in ("/", "") or path.endswith((".html", "sw.js")):
            self.send_header("Cache-Control", "no-cache, no-store, must-revalidate")
        else:
            # pyodide 运行时 / 轮子 / 字体 版本固定，可放心长缓存
            self.send_header("Cache-Control", "public, max-age=604800")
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
