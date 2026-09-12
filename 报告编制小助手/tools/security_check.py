# -*- coding: utf-8 -*-
"""安全暴露面回归自检。

用途：改完 serve_cloud.py 或重新部署后，一条命令确认「必需资源可达 + 运维文件不可达」。
只测 404 会漏掉功能被误伤，因此本脚本做双向断言。

用法：
    python security_check.py                      # 默认测本地 http://127.0.0.1:8099
    python security_check.py https://<站点域名>    # 测已部署的线上站点

依赖：仅标准库（urllib），无第三方包。
"""
import ssl
import sys
import urllib.error
import urllib.request

DEFAULT_BASE = "http://127.0.0.1:8099"

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# (路径, 期望状态码, 说明)
CASES = [
    # ---- 站点运行必需：必须 200 ----
    ("/", 200, "首页"),
    ("/index.html", 200, "入口页"),
    ("/sw.js", 200, "Service Worker"),
    ("/manifest.json", 200, "PWA 清单"),
    ("/engine_files.json", 200, "引擎注入清单"),
    ("/css/style.css", 200, "样式表"),
    ("/js/app.js", 200, "前端主逻辑"),
    ("/js/api-offline.js", 200, "离线适配层"),
    ("/js/pyodide_bridge.js", 200, "RPC 客户端"),
    ("/js/pyodide_worker.js", 200, "Worker"),
    ("/pyodide/pyodide.js", 200, "Pyodide 运行时"),
    ("/pyodide/python_stdlib.zip", 200, "Python 标准库"),
    ("/py/engine_bridge.py", 200, "引擎桥接层"),
    ("/py/backend/config.py", 200, "引擎源码（客户端必需）"),
    ("/py/fonts/SimHei.ttf", 200, "中文字体"),
    ("/pywheels/manifest.json", 200, "轮子清单"),
    # ---- 暴露面：必须 404 ----
    ("/py/", 404, "目录列表（引擎目录）"),
    ("/js/", 404, "目录列表（前端目录）"),
    ("/pyodide/", 404, "目录列表（运行时目录）"),
    ("/pywheels/", 404, "目录列表（轮子目录）"),
    ("/serve_cloud.py", 404, "服务端源码"),
    ("/serve.py", 404, "本地服务脚本"),
    ("/server.js", 404, "Node 兜底服务"),
    ("/README-PWA.md", 404, "交付文档"),
    ("/./serve_cloud.py", 404, "绕过尝试 ./"),
    ("//serve_cloud.py", 404, "绕过尝试 //"),
]


def main():
    base = sys.argv[1].rstrip("/") if len(sys.argv) > 1 else DEFAULT_BASE
    print("检测目标: %s\n" % base)

    opener = urllib.request.build_opener(
        urllib.request.ProxyHandler({}),
        urllib.request.HTTPSHandler(context=ssl.create_default_context()),
    )

    passed = failed = 0
    for path, expect, note in CASES:
        try:
            req = urllib.request.Request(base + path, headers={"User-Agent": "sec-check/1.0"})
            with opener.open(req, timeout=25) as r:
                code = r.status
        except urllib.error.HTTPError as e:
            code = e.code
        except Exception as e:
            code = -1
            note += " (%s)" % e

        ok = code == expect
        passed += ok
        failed += (not ok)
        print("%s  期望%3d 实际%3d  %-28s %s"
              % ("PASS" if ok else "FAIL", expect, code, path, note))

    print("\n合计: %d 通过 / %d 失败" % (passed, failed))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
