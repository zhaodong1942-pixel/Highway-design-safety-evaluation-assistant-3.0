# -*- coding: utf-8 -*-
"""离线版本地服务（Python 方案）。

用法：python serve.py
功能：以本目录为站点根起静态服务，自动选择空闲端口（8080 起），自动打开浏览器。
完全离线可用（资源全部在本地目录），无任何外部网络依赖。
"""
import mimetypes
import os
import socket
import sys
import threading
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

# 显式注册关键 MIME（不依赖 Python mimetypes 默认值；浏览器对 .wasm 严格要求 application/wasm）
mimetypes.add_type("application/wasm", ".wasm")
mimetypes.add_type("font/ttf", ".ttf")
mimetypes.add_type("application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".docx")
mimetypes.add_type("application/octet-stream", ".whl")

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

ROOT = os.path.dirname(os.path.abspath(__file__))
os.chdir(ROOT)
sys.path.insert(0, os.path.join(ROOT, "py"))
import ai_proxy  # noqa: E402
class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **k):
        super().__init__(*a, directory=ROOT, **k)

    def do_GET(self):
        if self.path.split("?")[0] == "/ai.env":   # AI 配置文件不对外提供
            self.send_error(404, "Not Found")
            return
        return super().do_GET()

    def do_POST(self):
        if not ai_proxy.handle_post(self):
            self.send_error(404, "Not Found")


def find_port(start=8080, tries=20):
    for p in range(start, start + tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind(("127.0.0.1", p))
                return p
            except OSError:
                continue
    return None


def main():
    port = find_port()
    if port is None:
        print("[错误] 8080-8099 端口均被占用，请关闭占用程序后重试。")
        try:
            input("按回车退出…")
        except EOFError:
            pass
        return 1

    httpd = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    url = "http://127.0.0.1:%d" % port
    print("=" * 52)
    print("  公路项目安全性评价报告编制小助手（离线版）")
    print("  访问地址: %s" % url)
    print("  首次打开需稍候（本地加载 Pyodide 运行时）。")
    print("  关闭本窗口即停止服务。")
    print("=" * 52)
    try:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    except Exception:
        pass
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
