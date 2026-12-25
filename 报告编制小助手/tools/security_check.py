# -*- coding: utf-8 -*-
"""安全回归自检（暴露面 + 安全响应头），支持主站与下载站两套用例。

用途：改完 serve_cloud.py / serve_download.py 或重新部署后，一条命令确认：
  1) 必需资源仍可达（防功能被误伤）
  2) 运维文件与目录列表仍不可达（防加固失效）
  3) 安全响应头已注入，且错误响应不带长缓存（防回退）

用法：
    python security_check.py                          # 本地 http://127.0.0.1:8099，自动识别站点类型
    python security_check.py https://<站点域名>        # 已部署的线上站点
    python security_check.py <url> --dl               # 强制用下载站用例集（--main 反之）
    python security_check.py <url> --profile dl       # 同上，显式写法
    python security_check.py <url> --no-headers       # 只跑暴露面
    python security_check.py <url> --direct           # 不做缓存击穿，直接看 CDN 现状
    python security_check.py --help                   # 显示本帮助

注意：不传 URL 时目标是**本机** http://127.0.0.1:8099。如果想测线上站点却忘了传
URL，所有断言都会因连不上而全红（状态码 -1），脚本会在末尾给出提示，别误判成
「加固失效」。

为什么默认做「缓存击穿」：CDN 可能仍持有一份**改造前**的旧副本，直连会拿到旧响应，
从而误判「安全头没生效」。默认给 URL 加一次性查询参数逼回源站；同时把直连的 CDN
缓存状态打印出来，一眼看出是否还有旧副本。

依赖：仅标准库。
"""
import random
import ssl
import sys
import time
import urllib.error
import urllib.request

DEFAULT_BASE = "http://127.0.0.1:8099"

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# 用例：(路径, 期望状态码, 说明, HTTP 方法)
CASES = {
    # ---- 主站（Pyodide 离线版）----
    "main": [
        # 站点运行必需：必须 200
        ("/", 200, "首页", "GET"),
        ("/index.html", 200, "入口页", "GET"),
        ("/sw.js", 200, "Service Worker", "GET"),
        ("/manifest.json", 200, "PWA 清单", "GET"),
        ("/engine_files.json", 200, "引擎注入清单", "GET"),
        ("/css/style.css", 200, "样式表", "GET"),
        ("/js/app.js", 200, "前端主逻辑", "GET"),
        ("/js/api-offline.js", 200, "离线适配层", "GET"),
        ("/js/pyodide_bridge.js", 200, "RPC 客户端", "GET"),
        ("/js/pyodide_worker.js", 200, "Worker", "GET"),
        ("/pyodide/pyodide.js", 200, "Pyodide 运行时", "GET"),
        ("/pyodide/python_stdlib.zip", 200, "Python 标准库", "HEAD"),
        ("/py/engine_bridge.py", 200, "引擎桥接层", "GET"),
        ("/py/backend/config.py", 200, "引擎源码（客户端必需）", "GET"),
        ("/py/fonts/SimHei.ttf", 200, "中文字体", "HEAD"),
        ("/pywheels/manifest.json", 200, "轮子清单", "GET"),
        # 暴露面：必须 404
        ("/py/", 404, "目录列表（引擎目录）", "GET"),
        ("/js/", 404, "目录列表（前端目录）", "GET"),
        ("/pyodide/", 404, "目录列表（运行时目录）", "GET"),
        ("/pywheels/", 404, "目录列表（轮子目录）", "GET"),
        ("/serve_cloud.py", 404, "服务端源码", "GET"),
        ("/serve.py", 404, "本地服务脚本", "GET"),
        ("/server.js", 404, "Node 兜底服务", "GET"),
        ("/README-PWA.md", 404, "交付文档", "GET"),
        ("/./serve_cloud.py", 404, "绕过尝试 ./", "GET"),
        ("//serve_cloud.py", 404, "绕过尝试 //", "GET"),
    ],
    # ---- 下载站（离线包分发）----
    "dl": [
        ("/", 200, "下载页", "GET"),
        ("/index.html", 200, "入口页", "GET"),
        ("/download", 200, "离线包下载端点（中文名 + 附件头）", "HEAD"),
        ("/serve_download.py", 404, "服务端源码", "GET"),
        ("/./serve_download.py", 404, "绕过尝试 ./", "GET"),
        ("/zzz-not-exist", 404, "未知路径", "GET"),
        ("/.git/config", (403, 404), "版本库配置（403=网关拦截，同样安全）", "GET"),
        ("/py/", 404, "目录列表", "GET"),
    ],
}

# 安全响应头断言位置，以及用于验证「错误响应不缓存」的路径
HEADER_PATHS = {
    "main": ["/", "/index.html", "/js/app.js", "/sw.js"],
    "dl": ["/", "/index.html"],
}
NO_CACHE_PATH = {"main": "/no-such-file.js", "dl": "/zzz-not-exist"}

# (头名, 期望值)；值为 None 表示「存在即可」，以 "contains:" 开头表示包含匹配
SEC_HEADERS = [
    ("x-content-type-options", "nosniff"),
    ("referrer-policy", "no-referrer"),
    ("permissions-policy", "contains:geolocation=()"),
    ("content-security-policy-report-only", None),
]


def build_opener():
    return urllib.request.build_opener(
        urllib.request.ProxyHandler({}),
        urllib.request.HTTPSHandler(context=ssl.create_default_context()),
    )


def fetch(opener, url, method="GET"):
    """返回 (状态码, 小写头字典)。网络异常返回 (-1, {})。"""
    try:
        req = urllib.request.Request(url, method=method,
                                     headers={"User-Agent": "sec-check/1.0",
                                              "Cache-Control": "no-cache"})
        with opener.open(req, timeout=45) as r:
            return r.status, {k.lower(): v for k, v in r.headers.items()}
    except urllib.error.HTTPError as e:
        return e.code, {k.lower(): v for k, v in e.headers.items()}
    except Exception:
        return -1, {}


def detect_profile(base, opener):
    """自动识别站点类型：下载站有 /download，主站有 /engine_files.json。"""
    code, _ = fetch(opener, base + "/download", method="HEAD")
    if code == 200:
        return "dl"
    code, _ = fetch(opener, base + "/engine_files.json")
    if code == 200:
        return "main"
    return "main"


def bust():
    return "?__sec=%d" % random.randint(10 ** 8, 10 ** 9)


def check_status(base, opener, profile):
    print("=" * 74)
    print("一、暴露面与可达性（双向断言）  [用例集: %s]" % profile)
    print("=" * 74)
    passed = failed = 0

    def _ok(code, expect):
        return code in expect if isinstance(expect, (tuple, list, set)) else code == expect

    def _fmt(expect):
        return "/".join(str(x) for x in expect) if isinstance(expect, (tuple, list, set)) else "%3d" % expect

    for path, expect, note, method in CASES[profile]:
        code, _ = fetch(opener, base + path, method=method)
        ok = _ok(code, expect)
        extra = ""
        if not ok:
            # 失败时做一次缓存击穿，区分「源站真出错」与「CDN 还压着改造前的旧副本」
            code2, _ = fetch(opener, base + path + bust(), method=method)
            if _ok(code2, expect):
                extra = "  ← 源站已正确(%d)，当前为 CDN 旧副本，待缓存过期自愈" % code2
            else:
                extra = "  ← 源站也是 %d，需排查" % code2
        passed += ok
        failed += (not ok)
        print("%s  期望%s 实际%3d  %-28s %s%s"
              % ("PASS" if ok else "FAIL", _fmt(expect), code, path, note, extra))
    return passed, failed


def check_headers(base, opener, profile, bust_cache=True):
    print()
    print("=" * 74)
    print("二、安全响应头%s" % ("（已缓存击穿，测源站真实行为）" if bust_cache else "（直连，反映 CDN 现状）"))
    print("=" * 74)
    passed = failed = 0
    for path in HEADER_PATHS[profile]:
        url = base + path + (bust() if bust_cache else "")
        code, h = fetch(opener, url)
        problems = []
        for name, want in SEC_HEADERS:
            got = h.get(name)
            if not got:
                problems.append("%s(缺失)" % name)
            elif want is None:
                pass
            elif want.startswith("contains:"):
                if want[9:] not in got:
                    problems.append("%s(值异常)" % name)
            elif got != want:
                problems.append("%s=%r" % (name, got))
        ok = (code == 200 and not problems)
        passed += ok
        failed += (not ok)
        print("%s  %-16s %s %s" % ("PASS" if ok else "FAIL", path, code,
                                   "全部安全头就位" if ok else " | ".join(problems)))

    ncp = NO_CACHE_PATH[profile]
    code, h = fetch(opener, base + ncp + (bust() if bust_cache else ""))
    cc = h.get("cache-control", "")
    ok = (code == 404 and "no-store" in cc)
    passed += ok
    failed += (not ok)
    print("%s  %-16s %s  Cache-Control=%s"
          % ("PASS" if ok else "FAIL", ncp, code, cc or "(无)"))

    if bust_cache:
        print()
        print("--- 附：CDN 缓存现状（直连，用于判断是否仍有改造前旧副本）---")
        for path in HEADER_PATHS[profile] + [ncp]:
            code, h = fetch(opener, base + path)
            tag = "有安全头" if h.get("x-content-type-options") else "★无安全头(旧副本)"
            print("    %-18s %s  eo-cache=%-6s age=%-7s %s"
                  % (path, code, h.get("eo-cache-status", "-"), h.get("age", "-"), tag))
    return passed, failed


def main():
    raw = sys.argv[1:]
    if "--help" in raw or "-h" in raw:
        print(__doc__.strip())
        return 0

    flags = set(a for a in raw if a.startswith("--"))

    # 位置参数（跳过 --profile 的取值，避免把 profile 名当成目标地址）
    positional = []
    skip_next = False
    for a in raw:
        if skip_next:
            skip_next = False
            continue
        if a == "--profile":
            skip_next = True
            continue
        if a.startswith("--"):
            continue
        positional.append(a)

    explicit_target = bool(positional)
    base = (positional[0] if positional else DEFAULT_BASE).rstrip("/")

    # 默认自动识别站点类型，避免因忘记指定 --profile 而套错用例集
    profile = "auto"
    if "--profile" in flags:
        i = raw.index("--profile")
        if i + 1 < len(raw):
            profile = raw[i + 1]
    elif "--dl" in flags:
        profile = "dl"
    elif "--main" in flags:
        profile = "main"

    opener = build_opener()
    print("检测目标: %s" % base)
    if not explicit_target:
        print("          (未指定目标，默认测本机服务；测线上请传入完整 URL)")
    print("时间    : %s" % time.strftime("%Y-%m-%d %H:%M:%S"))
    if profile == "auto":
        profile = detect_profile(base, opener)
        print("站点类型: %s（自动识别）" % profile)
    else:
        print("站点类型: %s" % profile)
    print()

    p1, f1 = check_status(base, opener, profile)
    p2 = f2 = 0
    if "--no-headers" not in flags:
        p2, f2 = check_headers(base, opener, profile, bust_cache=("--direct" not in flags))

    total_pass, total_fail = p1 + p2, f1 + f2
    print()
    print("=" * 74)
    print("合计: %d 通过 / %d 失败" % (total_pass, total_fail))

    if total_pass == 0 and total_fail:
        print()
        print("!! 全部请求不可达（状态码 -1）——这不是「加固失效」，而是目标没连上。")
        print("   请确认：")
        print("     - 本机服务是否已启动（默认目标 %s）；或" % DEFAULT_BASE)
        print("     - 是否漏传线上地址，例如：")
        print("       python security_check.py https://<站点域名>")
    return 1 if total_fail else 0


if __name__ == "__main__":
    sys.exit(main())
